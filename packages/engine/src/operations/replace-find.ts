/**
 * Replace part of the text of a paragraph (`replace` with `find`).
 *
 * `find` is the text to look for and `text` is what takes its place. The target is a paragraph, a table cell (`<tableId>:r<row>c<col>`), a table
 * (every cell) or `document` (every paragraph and table cell of the body, the headers, footers, footnotes and endnotes). The text is matched across runs; the runs around a match keep their
 * formatting, text that a tracked deletion removed is not matched, and a tracked edit marks only the characters that changed.
 */
import type { DocumentAST, Node } from '../ast';
import { hasTextBox, replaceTextSpans, textAroundMath, textOutsideBoxes, type RunEditOptions, type TextSpan } from '../ooxml/run-model';
import { visibleText } from '../ooxml/paragraph-text';
import { findNode, tableCellParagraphs } from './base';

/** The document-wide target of a replace with `find`. */
export const DOCUMENT_TARGET = 'document';

export interface FindReplaceInput {
  target: string;
  find: string;
  text: string;
  occurrence?: number;
  all?: boolean;
  matchCase: boolean;
  /** Writes the edits; `nextId` gives the id of a tracked change. */
  edit: Omit<RunEditOptions, 'plain' | 'fields' | 'notes'>;
  tracked: boolean;
  /** Raise the paragraph's version and keep its text in step after an edit. */
  expectedVersion?: number;
}

interface Place {
  /** The paragraph that holds the text. */
  paragraph: Element;
  /** Mirror paragraphs (mc:Fallback branch of an mc:AlternateContent text box) updated together and counted once. */
  mirrors?: Element[];
  /** The node whose version and text change with an edit: the paragraph's own node, or the table for a cell. */
  owner: Node;
  /** What to call the paragraph in a message. */
  label: string;
  text: string;
  /** Where inline equations stand in `text`; a match there is not a match of the paragraph's words. */
  math: { start: number; end: number }[];
}

function placeOf(paragraph: Element, owner: Node, label: string, mirrors?: Element[]): Place {
  return { paragraph, ...(mirrors?.length ? { mirrors } : {}), owner, label, ...textOutsideBoxes(paragraph) };
}

/** Direct paragraph children of every `w:txbxContent` below `root`, skipping deletions and nested `mc:AlternateContent`. */
function boxParagraphs(root: Element): Element[] {
  const out: Element[] = [];
  const collectContent = (box: Element): void => {
    for (let c = box.firstChild; c; c = c.nextSibling) {
      if (c.nodeType === 1 && (c as Element).tagName === 'w:p') out.push(c as Element);
    }
  };
  const walk = (el: Element): void => {
    for (let c = el.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) continue;
      const node = c as Element;
      const tag = node.tagName;
      if (tag === 'w:del' || tag === 'w:moveFrom' || tag === 'w:pPr' || tag === 'mc:AlternateContent') continue;
      if (tag === 'w:txbxContent') collectContent(node);
      else walk(node);
    }
  };
  walk(root);
  return out;
}

/** Text box paragraphs anchored inside `paragraph` (VML/DrawingML and mc:AlternateContent Choice+Fallback pairs). */
function textBoxPlaces(paragraph: Element, owner: Node, label: string): Place[] {
  if (!hasTextBox(paragraph)) return [];
  const out: Place[] = [];
  const addPlace = (p: Element, mirrors?: Element[]): void => {
    out.push(placeOf(p, owner, label, mirrors));
    out.push(...textBoxPlaces(p, owner, label));
  };
  const walk = (el: Element): void => {
    for (let c = el.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) continue;
      const node = c as Element;
      const tag = node.tagName;
      if (tag === 'w:del' || tag === 'w:moveFrom' || tag === 'w:pPr') continue;
      if (tag === 'mc:AlternateContent' && hasTextBox(node)) {
        const choice = Array.from(node.childNodes).find((n) => n.nodeType === 1 && (n as Element).tagName === 'mc:Choice') as Element | undefined;
        const fallback = Array.from(node.childNodes).find((n) => n.nodeType === 1 && (n as Element).tagName === 'mc:Fallback') as Element | undefined;
        const choicePs = choice ? boxParagraphs(choice) : [];
        const fallbackPs = fallback ? boxParagraphs(fallback) : [];
        choicePs.forEach((p, i) => addPlace(p, fallbackPs[i] ? [fallbackPs[i]] : undefined));
        if (choicePs.length === 0) fallbackPs.forEach((p) => addPlace(p));
        continue;
      }
      if (tag === 'w:txbxContent') {
        for (let child = node.firstChild; child; child = child.nextSibling) {
          if (child.nodeType === 1 && (child as Element).tagName === 'w:p') addPlace(child as Element);
        }
        continue;
      }
      walk(node);
    }
  };
  walk(paragraph);
  return out;
}

const refuse = (message: string, remedy: string): never => {
  throw Object.assign(new Error(`E_VALIDATION: ${message}`), { code: 'E_VALIDATION', retryable: false, remedy });
};

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

export function placesOf(ast: DocumentAST, target: string): Place[] {
  const fromTable = (table: Node): Place[] => {
    // A table inside a table has no cell address: its paragraphs are changed with the outer table and named by it.
    const inner = Array.from((table.xml as Element).getElementsByTagName('w:tbl')).filter((nested) => !inTextBox(nested as unknown as Element));
    return [
      ...tableCellParagraphs(table).map((c) => placeOf(c.paragraph, table, c.address)),
      ...inner.flatMap((nested) => tableCellParagraphs({ id: table.id, xml: nested } as unknown as Node).map((c) => placeOf(c.paragraph, table, c.paragraph.getAttribute('data-astra-id') || table.id))),
    ];
  };
  if (target === DOCUMENT_TARGET) {
    return ast.sections.flatMap((s) => s.nodes).flatMap((node): Place[] => {
      const xml = node.xml as Element | undefined;
      const base: Place[] = node.type === 'table'
        ? fromTable(node)
        // A paragraph that holds a chart is typed for the chart; its words are words all the same.
        : xml?.tagName === 'w:p'
          ? [placeOf(xml, node, node.id)]
          : [];
      return base.flatMap((p) => [p, ...textBoxPlaces(p.paragraph, p.owner, p.label)]);
    });
  }
  const node = findNode(ast, target);
  if (!node) throw new Error(`Node ${target} not found in AST`);
  const xml = node.xml as Element | undefined;
  if (node.type === 'table') return fromTable(node);
  if (!xml || xml.tagName !== 'w:p' || (node.type !== 'paragraph' && !visibleText(xml))) {
    return refuse(
      `replace with find edits text, but '${node.id}' is a ${node.type} node.`,
      "Target a paragraph id, a table cell ('<tableId>:r<row>c<col>'), a table id or 'document'.",
    );
  }
  const tableId = /^(.+):r\d+c\d+(?::p\d+)?$/.exec(node.id)?.[1];
  const owner = tableId ? findNode(ast, tableId) ?? node : node;
  return [placeOf(xml, owner, node.id)];
}

/** True for an element inside a text box, or inside the copy of one that an older reader uses. */
export function inTextBox(el: Element): boolean {
  for (let up = el.parentNode as Element | null; up; up = up.parentNode as Element | null) {
    if (up.tagName === 'w:txbxContent' || up.tagName === 'mc:Fallback') return true;
  }
  return false;
}

/** Puts a paragraph back as it was, in place, so that the nodes that point at it stay valid. */
function restore(paragraph: Element, saved: Element): void {
  while (paragraph.firstChild) paragraph.removeChild(paragraph.firstChild);
  for (const attr of Array.from(paragraph.attributes)) paragraph.removeAttribute(attr.name);
  for (const attr of Array.from(saved.attributes)) paragraph.setAttribute(attr.name, attr.value);
  for (const child of Array.from(saved.childNodes)) paragraph.appendChild(child.cloneNode(true));
}

export interface FindReplaceResult {
  warnings: string[];
  revisionIds: number[];
}

export function executeFindReplace(ast: DocumentAST, input: FindReplaceInput): FindReplaceResult {
  const { find, text, occurrence, all } = input;
  if (find.length === 0 || find.length > 1000) refuse("'find' must be 1 to 1000 characters.", 'Pass the exact text to look for.');
  if (occurrence !== undefined && (!Number.isInteger(occurrence) || occurrence < 1)) refuse("'occurrence' counts from 1.", "Pass occurrence: 1 for the first match, 2 for the second, and so on, or all: true.");
  if (occurrence !== undefined && all === true) refuse("Pass either 'occurrence' or 'all', not both.", 'Use occurrence to change one match and all to change every match.');

  const places = placesOf(ast, input.target);
  const pattern = new RegExp(escapeRegExp(find), input.matchCase ? 'gu' : 'giu');
  const found = places.map((place) => ({
    place,
    hits: Array.from(place.text.matchAll(pattern), (m) => ({ start: m.index!, end: m.index! + m[0].length }))
      // A match may hold a whole formula among other words; one that starts or ends inside a formula, or is only the formula, is not text.
      .filter((hit) => !place.math.some((equation) => hit.start < equation.end && hit.end > equation.start
        && !(hit.start <= equation.start && hit.end >= equation.end && hit.end - hit.start > equation.end - equation.start))),
  }));
  const total = found.reduce((n, f) => n + f.hits.length, 0);
  const where = input.target === DOCUMENT_TARGET ? 'in the document' : `in '${input.target}'`;
  if (total === 0) {
    if (places.some((place) => place.math.some((equation) => place.text.slice(equation.start, equation.end).match(pattern)))) {
      refuse(
        `The text '${find}' stands only inside an equation ${where}, which replace does not change.`,
        "Change the formula with action 'equation' operation 'replace' on the paragraph, which keeps the words around it (give find, the LaTeX of the formula, when there are several), or look for words outside it.",
      );
    }
    refuse(
      `The text '${find}' was not found ${where}${input.matchCase ? ' (the match is case-sensitive)' : ''}.`,
      `Check the exact text with search_content or inspect_document. Pass matchCase: false to ignore capitals. Text that a tracked deletion removed is not matched.${places.some((place) => place.math.length > 0) ? ' A formula reads as \\(its LaTeX\\), as inspect shows it.' : ''}`,
    );
  }
  if (occurrence !== undefined && occurrence > total) {
    refuse(`Occurrence ${occurrence} of '${find}' does not exist: ${where} there ${total === 1 ? 'is only 1 match' : `are only ${total} matches`}.`, `Pass an occurrence from 1 to ${total}, or all: true.`);
  }
  if (occurrence === undefined && all !== true && total > 1) {
    refuse(
      `'${find}' occurs ${total} times ${where}, so it is not clear which one to replace.`,
      `Pass occurrence (1 to ${total}) to replace one match, or all: true to replace every match.`,
    );
  }

  // Which matches change, counted in reading order across the places.
  let seen = 0;
  const chosen = found.map(({ place, hits }) => ({
    place,
    spans: hits.filter(() => { seen += 1; return all === true || occurrence === undefined || seen === occurrence; }).map((h): TextSpan => ({ ...h, text })),
  })).filter((c) => c.spans.length > 0);

  const saved = chosen.map((c) => ({
    paragraph: c.place.paragraph.cloneNode(true) as Element,
    mirrors: (c.place.mirrors ?? []).map((m) => ({ el: m, copy: m.cloneNode(true) as Element })),
  }));
  const revisionIds: number[] = [];
  let done = 0;
  try {
    for (const c of chosen) {
      const opts = { ...input.edit, plain: false, skipTextBoxes: true };
      revisionIds.push(...replaceTextSpans(c.place.paragraph, c.spans, opts, c.place.text));
      for (const mirror of c.place.mirrors ?? []) {
        if (textOutsideBoxes(mirror).text === c.place.text) {
          revisionIds.push(...replaceTextSpans(mirror, c.spans, opts, c.place.text));
        }
      }
      done += 1;
    }
  } catch (err) {
    // One refused paragraph must not leave the others half-edited.
    for (let i = 0; i <= done && i < chosen.length; i++) {
      restore(chosen[i].place.paragraph, saved[i].paragraph);
      for (const m of saved[i].mirrors) restore(m.el, m.copy);
    }
    throw err;
  }

  const touched = new Set<Node>();
  for (const c of chosen) {
    const owner = c.place.owner;
    if (!touched.has(owner)) {
      touched.add(owner);
      owner.version += 1;
    }
    const xml = owner.xml as Element | undefined;
    const targetXml = xml ?? c.place.paragraph;
    owner.metadata.text = targetXml.tagName === 'w:tbl' ? visibleText(targetXml) : textAroundMath(targetXml)?.text ?? visibleText(targetXml);
    if (input.tracked && revisionIds.length) owner.metadata.hasTrackedChanges = true;
  }

  const changed = chosen.reduce((n, c) => n + c.spans.length, 0);
  const note = `Replaced ${changed} occurrence${changed === 1 ? '' : 's'} of '${find}'${chosen.length > 1 ? ` in ${chosen.length} paragraphs` : ''}.`;
  return { warnings: [note], revisionIds };
}
