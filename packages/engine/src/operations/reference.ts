// Labels on the things of a document and cross-references to them: `REF` for equations, figures, tables and sections, `NOTEREF` for
// footnotes and `PAGEREF` for pages, each through a hidden bookmark.
import { XMLSerializer } from '@xmldom/xmldom';
import { DocumentAST, Node, calculateNodeChecksumSync } from '../ast';
import { createWordElement } from '../ooxml/ns';
import { stylesFromDom } from '../ooxml/heading-level';
import { textWithMath } from '../ooxml/math-text';
import { allocateNextBookmarkId } from '../manipulators/relationships';
import { takeRevisionId } from '../ooxml/revision-ids';
import { appendRunText, visibleText } from '../ooxml/paragraph-text';
import { replaceTextSpans } from '../ooxml/run-model';
import { trackInsertedRuns, type RevisionContext } from '../ooxml/tracked-marks';
import { toError } from '../errors';
import { DocxParser } from '../parser';
import { findNode } from './base';
import { insertRunAtOffset } from './footnote';
import { isEquationTable, assertNewLabel, numberBookmarks, numberParagraphs } from './equation-table';
import { readNumberingSettings } from './numbering-settings';
import { bookmarkNameOf, fieldRuns, fieldsIn, fieldSpan, fieldValues, type ReferenceKind } from './numbering';
import { listLabels } from './list-labels';

export type ReferenceFormat = 'number' | 'bracketed' | 'mark' | 'full' | 'page';

const NOUN: Record<ReferenceKind, string> = { eq: 'equation', fig: 'figure', tab: 'table', sec: 'section', fn: 'footnote', page: 'page' };
const STYLE = 'CrossReference';

const bodyOf = (parser: DocxParser): Element => parser.getDocumentDom().getElementsByTagName('w:body')[0];

export function bookmarkStartOf(body: Element, name: string): Element | undefined {
  return Array.from(body.getElementsByTagName('w:bookmarkStart')).find((b) => b.getAttribute('w:name')?.toLowerCase() === name.toLowerCase());
}

function ancestorOrSelf(el: Node_ | null, tag: string): Element | null {
  for (let n = el; n; n = n.parentNode) if ((n as Element).tagName === tag) return n as Element;
  return null;
}
type Node_ = globalThis.Node;

/** The character style of cross-references: it changes nothing until someone styles it. */
function ensureReferenceStyle(parser: DocxParser): void {
  const styles = parser.getStylesDom();
  const root = styles?.getElementsByTagName('w:styles')[0];
  if (!styles || !root || Array.from(root.getElementsByTagName('w:style')).some((s) => s.getAttribute('w:styleId') === STYLE)) return;
  const style = createWordElement(styles, 'w:style');
  style.setAttribute('w:type', 'character');
  style.setAttribute('w:styleId', STYLE);
  style.setAttribute('w:customStyle', '1');
  const name = createWordElement(styles, 'w:name');
  name.setAttribute('w:val', 'Cross Reference');
  style.appendChild(name);
  style.appendChild(createWordElement(styles, 'w:qFormat'));
  root.appendChild(style);
}

function refresh(node: Node): void {
  const element = node.xml as Element;
  node.metadata.text = textWithMath(element);
  node.checksum = calculateNodeChecksumSync(new XMLSerializer().serializeToString(element));
  node.version += 1;
}

export interface ReferenceRequest {
  anchor: string;
  offset?: number;
  kind: ReferenceKind;
  label: string;
  format?: ReferenceFormat;
  strict?: boolean;
  /** A character of the paragraph that the reference replaces (compose). */
  mark?: string;
}

/** Writes a reference into a paragraph. The number it shows is computed with the others at the end of the batch. */
export function insertReference(request: ReferenceRequest, ast: DocumentAST, parser: DocxParser): { warnings: string[] } {
  const { anchor, offset, kind, label, strict } = request;
  const format = request.format ?? (kind === 'fn' ? 'mark' : 'number');
  if (format === 'mark' && kind !== 'fn') throw toError('E_VALIDATION', "format 'mark' is for footnotes", "use 'number', 'bracketed', 'full' or 'page'.");
  const node = findNode(ast, anchor);
  if (!node || (node.xml as Element).tagName !== 'w:p') {
    throw toError('E_VALIDATION', `'${anchor}' is not a paragraph, so it cannot hold a reference`, 'anchor on a paragraph, a heading or a table cell address.');
  }
  const paragraph = node.xml as Element;
  const doc = paragraph.ownerDocument as Document;
  const body = bodyOf(parser);
  const name = bookmarkNameOf(kind, label);
  const warnings: string[] = [];
  const text = (value: string): Element => {
    const r = createWordElement(doc, 'w:r');
    appendRunText(r, value);
    return r;
  };
  let runs: Element[];
  const start = bookmarkStartOf(body, name);
  if (!start) {
    const missing = `there is no ${kind} label '${label}'`;
    if (strict) throw toError('E_VALIDATION', missing, 'label the target first (field.setLabel, or label on the equation, caption or footnote), then cite it.');
    warnings.push(`${missing}: '??' was written; add the label, then insert the reference again`);
    runs = [text('??')];
  } else {
    ensureReferenceStyle(parser);
    const rPr = createWordElement(doc, 'w:rPr');
    const rStyle = createWordElement(doc, 'w:rStyle');
    rStyle.setAttribute('w:val', STYLE);
    rPr.appendChild(rStyle);
    const paged = kind === 'page' || format === 'page';
    const target = ancestorOrSelf(start, 'w:p');
    const numberedSection = kind === 'sec' && !paged && !!target && listLabels(body, ast.numbering, stylesFromDom(parser.getStylesDom())).has(target);
    let instruction = `REF ${name} \\h`;
    if (paged) instruction = `PAGEREF ${name} \\h`;
    else if (numberedSection) instruction = `REF ${name} \\r \\h`;
    else if (kind === 'fn') instruction = format === 'mark' ? `NOTEREF ${name} \\f \\h` : `NOTEREF ${name} \\h`;
    if (kind === 'sec' && !paged && !numberedSection && format !== 'full') {
      warnings.push(`sec:${label} has no heading number, so the reference shows the heading's text until the headings are numbered (list create, listType 'outline').`);
    }
    let shown = '?';
    if (paged) {
      const summary = parser.getStructuralSummary?.();
      // The page map is by block of the body, so climb from the bookmark to the block that holds it.
      let block: Node_ | null = start;
      while (block && block.parentNode !== body) block = block.parentNode;
      const host = ast.sections.flatMap((section) => section.nodes).find((n) => (n.xml as unknown) === block);
      shown = String((host && summary?.nodePages?.[host.id]) || 1);
      // Word is not asked to update on open: it does so before it has laid out the pages, and every page number then reads 1.
    }
    if (kind === 'fn' && format === 'mark' && !paged) {
      const vert = createWordElement(doc, 'w:vertAlign');
      vert.setAttribute('w:val', 'superscript');
      rPr.appendChild(vert);
    }
    const field = fieldRuns(doc, instruction, shown, rPr);
    const bracket = (inner: Element[]): Element[] => [text('('), ...inner, text(')')];
    runs = field;
    if (format === 'bracketed') runs = bracket(field);
    else if (format === 'full' && !(kind === 'sec' && !numberedSection)) {
      const prefix = kind === 'fn' || kind === 'page' ? NOUN[kind] : readNumberingSettings(parser).prefixes[kind];
      runs = [text(`${prefix} `), ...(kind === 'eq' ? bracket(field) : field)];
    }
  }
  const place = createWordElement(doc, 'w:r');
  if (request.mark !== undefined) putAtMark(paragraph, request.mark, place);
  else {
    const length = visibleText(paragraph).length;
    if (offset !== undefined && offset > length) throw toError('E_VALIDATION', `offset ${offset} is past the end of the paragraph, which has ${length} characters (a formula counts none)`, 'leave offset out to place the reference at the end.');
    insertRunAtOffset(paragraph, place, offset, () => takeRevisionId(ast));
  }
  for (const run of runs) place.parentNode?.insertBefore(run, place);
  place.parentNode?.removeChild(place);
  node.metadata.hasField = node.metadata.hasField || !!start;
  refresh(node);
  return { warnings };
}

/** Splits the run that holds `mark`, takes the character out and puts `place` where it was. */
function putAtMark(paragraph: Element, mark: string, place: Element): void {
  const text = Array.from(paragraph.getElementsByTagName('w:t')).find((t) => (t.textContent ?? '').includes(mark));
  const run = text?.parentNode as Element | undefined;
  if (!text || !run) throw toError('E_VALIDATION', 'the place of a reference is not in the paragraph', 'insert the reference with an offset.');
  const at = (text.textContent ?? '').indexOf(mark);
  const after = run.cloneNode(true) as Element;
  // The copy keeps what follows the mark; the run keeps what precedes it.
  const index = Array.from(run.childNodes).indexOf(text);
  for (let i = after.childNodes.length - 1; i >= 0; i--) {
    const child = after.childNodes[i] as Element;
    if (i < index && child.tagName !== 'w:rPr') after.removeChild(child);
  }
  while (run.childNodes.length > index + 1) run.removeChild(run.childNodes[index + 1]);
  const write = (t: Element, value: string): void => {
    while (t.firstChild) t.removeChild(t.firstChild);
    t.appendChild((t.ownerDocument as Document).createTextNode(value));
    t.setAttribute('xml:space', 'preserve');
  };
  const rest = Array.from(after.childNodes).find((c) => (c as Element).tagName === 'w:t') as Element;
  write(rest, (text.textContent ?? '').slice(at + 1));
  write(text, (text.textContent ?? '').slice(0, at));
  const parent = run.parentNode as Element;
  parent.insertBefore(after, run.nextSibling);
  parent.insertBefore(place, after);
}

/** Puts a bookmark around the children `first` to `last` of one element, or an empty one before `first`. */
function wrap(body: Element, first: Node_ | null, last: Node_ | null, parent: Element, name: string): void {
  const doc = parent.ownerDocument as Document;
  const id = String(allocateNextBookmarkId(doc));
  const start = createWordElement(doc, 'w:bookmarkStart');
  start.setAttribute('w:id', id);
  start.setAttribute('w:name', name);
  const end = createWordElement(doc, 'w:bookmarkEnd');
  end.setAttribute('w:id', id);
  parent.insertBefore(start, first);
  parent.insertBefore(end, last ? last.nextSibling : start.nextSibling);
}

/** Whether a caption is that of a figure or of a table, from its number field or its first word. */
export function captionKindOf(paragraph: Element): 'fig' | 'tab' | undefined {
  const sequence = fieldsIn(paragraph).map((f) => f.instruction.trim().split(/\s+/)).find((words) => words[0]?.toUpperCase() === 'SEQ')?.[1];
  const word = (sequence ?? textWithMath(paragraph)).trim();
  if (/^(figure|fig\b)/i.test(word)) return 'fig';
  return /^table\b/i.test(word) ? 'tab' : undefined;
}

/** Labels the footnote whose mark this run holds. */
export function labelNoteMark(run: Element, label: string, parser: DocxParser): void {
  const body = bodyOf(parser);
  const name = bookmarkNameOf('fn', label);
  assertNewLabel(body, name, label);
  wrap(body, run, run, run.parentNode as Element, name);
}

/** A field code cannot be changed as a tracked change here, so a tracked request says so. */
function restartNumbered(paragraph: Element, sequences: string[], startAt: number, track: RevisionContext | undefined, warn: ((text: string) => void) | undefined): void {
  restartSequence(paragraph, sequences, startAt);
  if (track) warn?.('The new start number of the caption is not a tracked change: rejecting the changes keeps it.');
}

/** Writes `\\r` into the `SEQ` field of a caption that is numbered already. */
function restartSequence(paragraph: Element, sequences: string[], startAt: number): void {
  const texts = [...Array.from(paragraph.getElementsByTagName('w:instrText')), ...Array.from(paragraph.getElementsByTagName('w:fldSimple'))];
  for (const el of texts) {
    const simple = el.tagName === 'w:fldSimple';
    const written = (simple ? el.getAttribute('w:instr') : el.textContent) ?? '';
    const [type, name] = written.trim().split(/\s+/);
    if (type?.toUpperCase() !== 'SEQ' || !sequences.includes((name ?? '').toLowerCase())) continue;
    const next = `${written.replace(/\s*\\r\s+\d+/, '').trimEnd()} \\r ${startAt} `;
    if (simple) el.setAttribute('w:instr', next);
    else el.textContent = next;
    return;
  }
}

/** The first and last child of `paragraph` that make up its first `SEQ` field of one of these sequences. */
export function sequenceSpan(paragraph: Element, sequences: string[]): [Element, Element] | null {
  const field = fieldsIn(paragraph).find((f) => {
    const [type, name] = f.instruction.trim().split(/\s+/);
    return type?.toUpperCase() === 'SEQ' && sequences.includes((name ?? '').toLowerCase());
  });
  if (!field) return null;
  const span = fieldSpan(field);
  return span.length > 0 && span[0].parentNode === paragraph ? [span[0], span[span.length - 1]] : null;
}

/**
 * Turns the number of a caption into a `SEQ` field and gives it a label. A number that was typed ("Table 3: Results") is replaced, and a
 * text without one ("Results") gets the word and the number in front. A caption that has its field keeps it. A typed number that the
 * replacement changes is said in `warn`.
 */
/** A start number is written into the field of a numbered caption, so it needs the label that makes one. */
export function assertNumbered(label: unknown, startAt: unknown): void {
  if (startAt === undefined || label !== undefined) return;
  throw toError('E_VALIDATION', 'startAt is for a numbered caption', 'give the caption a label, a name to cite it by.');
}

/** `startAt`: the number this caption takes; the later captions of its sequence count on from it. */
export function numberCaption(node: Node, kind: 'fig' | 'tab', label: string, ast: DocumentAST, parser: DocxParser, track?: RevisionContext, warn?: (text: string) => void, startAt?: number): number[] {
  const body = bodyOf(parser);
  const name = bookmarkNameOf(kind, label);
  const paragraph = node.xml as Element;
  const existing = bookmarkStartOf(body, name);
  if (!(existing && ancestorOrSelf(existing, 'w:p') === paragraph)) assertNewLabel(body, name, label);
  const sequences = kind === 'fig' ? ['figure', 'fig'] : ['table'];
  const restart = startAt === undefined ? '' : ` \\r ${startAt}`;
  if (existing && ancestorOrSelf(existing, 'w:p') === paragraph) {
    if (startAt !== undefined) restartNumbered(paragraph, sequences, startAt, track, warn);
    return [];
  }
  const ids: number[] = [];
  let span = sequenceSpan(paragraph, sequences);
  let added: Element[] | undefined;
  if (!span) {
    const written = textWithMath(paragraph);
    const match = (kind === 'fig' ? /^\s*(figure|fig\.)\s*(\d*(?:\.\d+)*)/i : /^\s*(table)\s*(\d*(?:\.\d+)*)/i).exec(written);
    const word = match ? match[1] : kind === 'fig' ? 'Figure' : 'Table';
    // Only the start of the caption is written, so its formulas and formatting stay.
    const start = match ? { start: 0, end: match[0].length, text: `${word} ` } : { start: 0, end: 0, text: written.trim() ? `${word} : ` : `${word} ` };
    ids.push(...replaceTextSpans(paragraph, [start], { tracked: !!track, author: track?.author ?? '', date: track?.date ?? '', nextId: () => takeRevisionId(ast) }));
    const doc = paragraph.ownerDocument as Document;
    const field = fieldRuns(doc, `SEQ ${kind === 'fig' ? 'Figure' : 'Table'} \\* ARABIC${restart}`, '0');
    const place = createWordElement(doc, 'w:r');
    insertRunAtOffset(paragraph, place, word.length + 1, () => takeRevisionId(ast));
    for (const run of field) place.parentNode?.insertBefore(run, place);
    place.parentNode?.removeChild(place);
    const typed = /^\d+$/.test(match?.[2] ?? '') ? Number(match![2]) : undefined;
    const begin = field.map((run) => run.getElementsByTagName('w:fldChar')[0]).find((mark) => mark?.getAttribute('w:fldCharType') === 'begin');
    const next = Number(begin && fieldValues(body).get(begin));
    if (typed !== undefined && next > 0 && typed !== next) {
      warn?.(`The caption was typed with number ${typed} and shows ${next}: a labelled caption is numbered by a field, in the order of the document. To keep a number of your own, leave label out.`);
    }
    added = field;
    span = sequenceSpan(paragraph, sequences);
  }
  else if (startAt !== undefined) restartNumbered(paragraph, sequences, startAt, track, warn);
  if (!span) throw toError('E_VALIDATION', `the caption of '${node.id}' cannot be numbered`, 'write the caption again with setCaption.');
  wrap(body, span[0], span[1], paragraph, name);
  // Marked as inserted only now: the field is found and labelled while its runs are still in the paragraph.
  if (track && added) ids.push(...trackInsertedRuns(added, track));
  node.metadata.hasField = true;
  node.metadata.hasBookmark = true;
  refresh(node);
  return ids;
}

/** Gives the thing at `anchor` a label that references can name. */
export function setLabel(anchor: string, kind: ReferenceKind, label: string, ast: DocumentAST, parser: DocxParser, offset?: number): void {
  const node = findNode(ast, anchor);
  if (!node) throw toError('E_VALIDATION', `there is no node '${anchor}' to label`, 'take an id from inspect_document.');
  const body = bodyOf(parser);
  const name = bookmarkNameOf(kind, label);
  assertNewLabel(body, name, label);
  const element = node.xml as Element;
  const refuse = (what: string, remedy: string): never => { throw toError('E_VALIDATION', `'${anchor}' ${what}`, remedy); };

  if (kind === 'eq') {
    const numberParagraph = isEquationTable(element) ? numberParagraphs(element)[0] : undefined;
    const mark = numberParagraph && numberBookmarks(numberParagraph).mark;
    if (!numberParagraph || !mark) refuse('is not a numbered equation', "insert the equation with number:'auto' first.");
    const end = Array.from(numberParagraph!.getElementsByTagName('w:bookmarkEnd')).find((b) => b.getAttribute('w:id') === mark!.getAttribute('w:id'));
    wrap(body, mark!.nextSibling, end!.previousSibling, numberParagraph!, name);
  } else if (kind === 'fig' || kind === 'tab') {
    const sequences = kind === 'fig' ? ['figure', 'fig'] : ['table'];
    const around = [element, element.previousSibling, element.nextSibling] as (Element | null)[];
    const found = around.map((el) => (el?.tagName === 'w:p' ? { paragraph: el, span: sequenceSpan(el, sequences) } : null)).find((c) => c?.span);
    if (!found?.span) refuse(`has no numbered ${NOUN[kind]} caption`, 'add the caption with setCaption and a label; that numbers it.');
    wrap(body, found!.span![0], found!.span![1], found!.paragraph, name);
  } else if (kind === 'fn') {
    // Each mark with the number of characters before it, which is what `offset` of footnote.insert counts.
    const marks: { run: Element; at: number }[] = [];
    let at = 0;
    for (const each of Array.from(element.getElementsByTagName('w:r'))) {
      if (each.getElementsByTagName('w:footnoteReference').length > 0) marks.push({ run: each, at });
      else at += visibleText(each).length;
    }
    if (marks.length === 0) refuse('has no footnote mark', 'anchor on the paragraph that holds the footnote.');
    if (marks.length > 1 && offset === undefined) refuse(`has ${marks.length} footnote marks`, `pass offset, the number of characters before the mark you mean: ${marks.map((m) => m.at).join(' or ')}.`);
    const run = offset === undefined ? marks[0].run : marks.find((m) => m.at >= offset)?.run;
    if (!run) refuse(`has no footnote mark at or after offset ${offset}`, `its marks are at ${marks.map((m) => m.at).join(', ')}.`);
    wrap(body, run!, run!, run!.parentNode as Element, name);
  } else {
    if (element.tagName !== 'w:p') refuse('is not a paragraph', 'label a heading or a paragraph.');
    const content = Array.from(element.childNodes).filter((c) => (c as Element).tagName !== 'w:pPr');
    if (kind === 'sec' && content.length > 0) wrap(body, content[0], content[content.length - 1], element, name);
    else wrap(body, content[0] ?? null, null, element, name);
  }
  node.metadata.hasBookmark = true;
  refresh(node);
}
