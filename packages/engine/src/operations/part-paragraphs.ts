/**
 * Paragraph operations on header and footer paragraphs.
 *
 * `replace`, `style`, `namedStyle` (apply), `clearFormat`, `insert` (a paragraph) and `delete` name a paragraph by its id. The ids of header and footer paragraphs come from `search_content`
 * and `inspect_document`. When the id belongs to a header or footer, the operation runs on a view of that one part: the same executors, with the same rules
 * (tracked changes, formatting that stays, fields that are kept), and the part is written back. A header that several sections share is edited once, and
 * the result names the sections.
 */
import { inTextBox, placesOf } from './replace-find';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import type { DocumentAST, Node } from '../ast';
import type { DocxParser } from '../parser';
import { visibleText } from '../ooxml/paragraph-text';
import { textAroundMath } from '../ooxml/run-model';
import { NOTE_PARTS } from '../parser/part-para-ids';
import { findNode } from './base';
import type { BaseOperation } from './base';

export interface PartRoute {
  /** The result of the executor, plus the notes for the caller. */
  warnings: string[];
  revisionIds?: number[];
}

const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';

/** The ids that a paragraph operation names: the target (one id or a list) or, for an insert, the anchor. */
function namedIds(op: BaseOperation & Record<string, unknown>, action: string): string[] {
  const raw = action === 'insert' ? op['anchor'] ?? (op['params'] as Record<string, unknown> | undefined)?.['anchor'] : op['target'] ?? (op['params'] as Record<string, unknown> | undefined)?.['target'];
  const list = Array.isArray(raw) ? raw : [raw];
  return list.filter((x): x is string => typeof x === 'string' && x.length > 0);
}

/** The header, footer or notes part that holds all of these paragraph ids, or null when the ids are not (all) in one part. */
function partOf(parser: DocxParser, ids: string[]): { part: string; ids: string[] } | null {
  if (ids.length === 0) return null;
  const parts = [...parser.getHeaderFooterParagraphIds(), ...parser.getNoteParagraphIds()];
  const hit = parts.find((p) => ids.every((id) => p.ids.includes(id)));
  return hit ? { part: hit.part, ids: hit.ids } : null;
}

/** Which sections use each header and footer part, and for which pages of them. Sections count from 1. */
function partUses(ast: DocumentAST, parser: DocxParser): Map<string, { kind: 'header' | 'footer'; pageType: string; sections: number[] }> {
  const uses = new Map<string, { kind: 'header' | 'footer'; pageType: string; sections: number[] }>();
  parser.getSectPrElements().forEach((sectPr, index) => {
    for (const kind of ['header', 'footer'] as const) {
      for (const ref of Array.from(sectPr.getElementsByTagName(`w:${kind}Reference`))) {
        const rId = ref.getAttribute('r:id');
        const rel = rId ? ast.relationships[rId] : undefined;
        if (!rel) continue;
        const part = `word/${rel.target.replace(/^\/?word\//, '')}`;
        const use = uses.get(part) ?? { kind, pageType: ref.getAttribute('w:type') || 'default', sections: [] };
        if (!use.sections.includes(index + 1)) use.sections.push(index + 1);
        uses.set(part, use);
      }
    }
  });
  return uses;
}

/** A header or footer and its paragraphs, with the ids that `style`, `replace`, `insert` and `delete` take. */
export interface HeaderFooterListing {
  part: 'header' | 'footer';
  pageType: string;
  sections: number[];
  paragraphs: Array<{ id: string; style?: string; text: string }>;
}

/** The headers and footers that a section uses: headers first, then footers, each in the order of the sections. */
export function listHeaderFooterParagraphs(ast: DocumentAST, parser: DocxParser): HeaderFooterListing[] {
  const uses = partUses(ast, parser);
  if (uses.size === 0) return [];
  const ids = new Map(parser.getHeaderFooterParagraphIds().map((p) => [p.part, p.ids] as const));
  const zip = parser.getZipAdapter();
  const listed: HeaderFooterListing[] = [];
  for (const [part, use] of uses) {
    const xml = zip.readTextOrNull(part);
    if (!xml) continue;
    const paragraphs = Array.from(new DOMParser().parseFromString(xml, 'text/xml').getElementsByTagName('w:p')).map((p, i) => {
      const style = p.getElementsByTagName('w:pStyle')[0]?.getAttribute('w:val') ?? undefined;
      return { id: ids.get(part)?.[i] ?? '', ...(style ? { style } : {}), text: visibleText(p as unknown as Element).slice(0, 200) };
    });
    listed.push({ part: use.kind, pageType: use.pageType, sections: use.sections, paragraphs });
  }
  return listed.sort((a, b) => Number(a.part === 'footer') - Number(b.part === 'footer') || a.sections[0] - b.sections[0]);
}

function standIn(id: string, paragraph: Element): Node {
  return {
    id,
    type: 'paragraph',
    xml: paragraph,
    metadata: {
      text: visibleText(paragraph),
      hasCitation: false,
      hasComment: paragraph.getElementsByTagName('w:commentReference').length > 0,
      hasBookmark: paragraph.getElementsByTagName('w:bookmarkStart').length > 0,
      hasTrackedChanges: paragraph.getElementsByTagName('w:ins').length > 0 || paragraph.getElementsByTagName('w:del').length > 0,
      hasEquation: false,
      hasField: paragraph.getElementsByTagName('w:instrText').length > 0 || paragraph.getElementsByTagName('w:fldSimple').length > 0,
      hasImage: paragraph.getElementsByTagName('w:drawing').length > 0,
      hasHyperlink: paragraph.getElementsByTagName('w:hyperlink').length > 0,
    },
    version: 1,
    checksum: '',
  } as Node;
}

const PART_ACTIONS: ReadonlySet<string> = new Set(['replace', 'style', 'namedStyle', 'clearFormat', 'insert', 'delete']);

/** The actions that edit a paragraph where it is, without adding or removing one. */
const IN_PLACE: ReadonlySet<string> = new Set(['replace', 'style', 'namedStyle', 'clearFormat']);

/** Runs an in-place edit on a paragraph of a table cell that is named by its id, as a paragraph of a table inside a table is. */
function runOnCellParagraph(action: string, ast: DocumentAST, ids: string[], execute: (view: DocumentAST) => unknown): PartRoute | null {
  if (!IN_PLACE.has(action)) return null;
  const tables = ast.sections.flatMap((s) => s.nodes).filter((n) => n.type === 'table');
  const found = ids.map((id) => {
    for (const table of tables) {
      const p = Array.from((table.xml as Element).getElementsByTagName('w:p')).find((el) => el.getAttribute('data-astra-id') === id || el.getAttribute('w14:paraId') === id);
      if (p) return { table, p, id };
    }
    return undefined;
  });
  if (found.some((hit) => !hit)) return null;
  const hits = found as Array<{ table: Node; p: Element; id: string }>;
  const view: DocumentAST = {
    ...ast,
    sections: [{ ...(ast.sections[0] ?? { id: 'cell', heading: null, pageSetup: null, version: 1 }), nodes: hits.map((hit) => standIn(hit.id, hit.p)) }],
  };
  const outcome = execute(view) as { warnings?: string[]; revisionIds?: number[] } | void;
  ast.nextChangeId = view.nextChangeId;
  for (const table of new Set(hits.map((hit) => hit.table))) {
    table.version += 1;
    table.metadata.text = visibleText(table.xml as Element);
  }
  return { warnings: [...(outcome?.warnings ?? [])], ...(outcome?.revisionIds?.length ? { revisionIds: outcome.revisionIds } : {}) };
}

/** Says why an operation that cannot reach into a note does not, where it would say that the paragraph is not found. */
function refuseNoteParagraph(op: BaseOperation & Record<string, unknown>, action: string, ast: DocumentAST, parser: DocxParser): void {
  const params = (op['params'] ?? {}) as Record<string, unknown>;
  const named = [op['anchor'], op['target'], params['anchor'], params['target']].flat().filter((x): x is string => typeof x === 'string' && x.length > 0);
  if (named.length === 0 || named.every((id) => findNode(ast, id) !== undefined)) return;
  if (parser.getNoteParagraphIds().some((p) => named.some((id) => p.ids.includes(id)))) {
    throw new Error(`E_VALIDATION: '${action}' does not act on a footnote or endnote paragraph. Remedy: name a paragraph of the body; the text of a note is changed with replace, style, namedStyle or clearFormat.`);
  }
}

/** How many relationships the XML of a part points at: `r:id`, `r:embed` and the like. */
function relationshipReferences(dom: Document): number {
  return Array.from(dom.getElementsByTagName('*')).reduce((n, el) => n + Array.from(el.attributes).filter((a) => a.name.startsWith('r:')).length, 0);
}

/** Writes an edited header, footer or notes part back into the package and into the lists the model holds. */
function writePart(ast: DocumentAST, parser: DocxParser, part: string, dom: Document, references: number): void {
  // A link or picture is stored as a relationship of the part that shows it, and the executors add relationships to the body only.
  if (relationshipReferences(dom) > references) {
    throw new Error(`E_VALIDATION: a link cannot be written into ${part}. Remedy: write the words without the link, or change the body only by naming its paragraph.`);
  }
  // A part is written as it is: the ids that the executors put on new paragraphs for the session are not part of the file.
  for (const el of Array.from(dom.getElementsByTagName('w:p'))) el.removeAttribute('data-astra-id');
  if (!dom.documentElement.hasAttribute('xmlns:w14') && Array.from(dom.documentElement.getElementsByTagName('w:p')).some((p) => p.hasAttribute('w14:paraId'))) {
    dom.documentElement.setAttributeNS('http://www.w3.org/2000/xmlns/', 'xmlns:w14', W14_NS);
  }
  parser.getZipAdapter().writeText(part, new XMLSerializer().serializeToString(dom));
  // The new paragraphs get their ids now, and the part says so, so a later edit names the same paragraph.
  parser.pinHeaderFooterParagraphIds(part);
  for (const map of [ast.headers, ast.footers]) {
    for (const [rId, entry] of Object.entries(map)) {
      const rel = ast.relationships[rId];
      if (rel && `word/${rel.target.replace(/^\/?word\//, '')}` === part) map[rId] = { ...entry, xml: dom.documentElement };
    }
  }
}

/** What a part is called in a message: header, footer, footnote or endnote. */
function partName(part: string): string {
  return /word\/(header|footer|footnote|endnote)/.exec(part)?.[1] ?? part;
}

/** Whether the operation is a `replace` with `find` whose target is the whole document. */
export function replacesInDocument(op: BaseOperation): boolean {
  const fields = op as BaseOperation & Record<string, unknown>;
  const params = (fields['params'] ?? {}) as Record<string, unknown>;
  return (params['target'] ?? fields['target']) === 'document' && (params['find'] ?? fields['find']) !== undefined;
}

/** Paragraph id -> text for headers, footers, footnotes and endnotes (used for dry-run previews of document-wide replace). */
export function snapshotPartParagraphTexts(parser: DocxParser): Map<string, string> {
  const out = new Map<string, string>();
  const zip = parser.getZipAdapter();
  for (const { part, ids } of [...parser.getHeaderFooterParagraphIds(), ...parser.getNoteParagraphIds()]) {
    const xml = zip.readTextOrNull(part);
    if (!xml) continue;
    const paragraphs = Array.from(new DOMParser().parseFromString(xml, 'text/xml').getElementsByTagName('w:p'));
    paragraphs.forEach((p, i) => {
      const id = ids[i];
      if (!id || out.has(id)) return;
      const el = p as unknown as Element;
      out.set(id, textAroundMath(el)?.text ?? visibleText(el));
    });
  }
  return out;
}

/** The parts beside the body that a document-wide `replace` looks in: headers and footers that a section uses, then the notes. */
function partsOfAReplace(ast: DocumentAST, parser: DocxParser): string[] {
  return [
    ...[...partUses(ast, parser)].sort(([, a], [, b]) => Number(a.kind === 'footer') - Number(b.kind === 'footer') || a.sections[0]! - b.sections[0]!).map(([part]) => part),
    'word/footnotes.xml',
    'word/endnotes.xml',
  ];
}

/** The paragraphs of a part as nodes. Those of a text box are reached through the paragraph that holds the box. */
function paragraphsOfPart(dom: Document, part: string, ids: readonly string[]): Node[] {
  return Array.from(dom.getElementsByTagName('w:p'))
    .map((p, i) => ({ p: p as unknown as Element, id: ids[i] ?? `${part}_p_${i}` }))
    .filter(({ p }) => !inTextBox(p))
    .map(({ p, id }) => standIn(id, p));
}

/** A paragraph that a document-wide `replace` looks in. */
export interface ReplacePlace {
  /** The id of the paragraph, or the address of the table cell. */
  label: string;
  kind: 'paragraph' | 'cell' | 'header' | 'footer' | 'footnote' | 'endnote';
  /** The words that can be found there. */
  text: string;
}

/** Every place that a document-wide `replace` looks in, so that a caller counts what the edit will change. Nothing is changed. */
export function replacePlaces(ast: DocumentAST, parser: DocxParser): ReplacePlace[] {
  const zip = parser.getZipAdapter();
  const listed = [...parser.getHeaderFooterParagraphIds(), ...parser.getNoteParagraphIds()];
  const inParts = new Map<string, ReplacePlace['kind']>();
  const nodes = partsOfAReplace(ast, parser).flatMap((part) => {
    const xml = zip.readTextOrNull(part);
    if (xml === null) return [];
    const dom = new DOMParser().parseFromString(xml, 'text/xml') as unknown as Document;
    const made = paragraphsOfPart(dom, part, listed.find((p) => p.part === part)?.ids ?? []);
    const kind = part.includes('footnotes') ? 'footnote' : part.includes('endnotes') ? 'endnote' : part.includes('header') ? 'header' : 'footer';
    for (const node of made) inParts.set(node.id, kind);
    return made;
  });
  const view: DocumentAST = { ...ast, sections: [...ast.sections, { id: 'parts', heading: null, pageSetup: null, version: 1, nodes }] };
  return placesOf(view, 'document').map((place) => ({
    label: place.label,
    kind: inParts.get(place.owner.id) ?? (place.owner.type === 'table' ? 'cell' : 'paragraph'),
    text: place.text,
  }));
}

/**
 * A `replace` with `find` on the whole document, as Word's Replace All does it: the body, then the headers and footers that a section uses,
 * then the footnotes and endnotes. They are one view, so that matches are counted, tracked and written the same way everywhere.
 */
export function replaceEverywhere(op: BaseOperation, ast: DocumentAST, parser: DocxParser, execute: (view: DocumentAST) => unknown): PartRoute {
  const fields = op as BaseOperation & Record<string, unknown>;
  const params = (fields['params'] ?? {}) as Record<string, unknown>;
  const needle = String(params['find'] ?? fields['find'] ?? '').toLowerCase();
  const zip = parser.getZipAdapter();
  const names = partsOfAReplace(ast, parser);
  const opened: Array<{ part: string; original: string; dom: Document; references: number; nodes: Node[] }> = [];
  for (const part of names) {
    const original = zip.readTextOrNull(part);
    if (original === null) continue;
    const holds = Array.from(new DOMParser().parseFromString(original, 'text/xml').getElementsByTagName('w:p'))
      .some((p) => (textAroundMath(p as unknown as Element)?.text ?? visibleText(p as unknown as Element)).toLowerCase().includes(needle));
    if (!holds) continue;
    parser.pinHeaderFooterParagraphIds(part);
    const dom = new DOMParser().parseFromString(zip.readText(part), 'text/xml') as unknown as Document;
    const ids = [...parser.getHeaderFooterParagraphIds(), ...parser.getNoteParagraphIds()].find((p) => p.part === part)?.ids ?? [];
    const nodes = paragraphsOfPart(dom, part, ids);
    opened.push({ part, original, dom, references: relationshipReferences(dom), nodes });
  }
  const view: DocumentAST = {
    ...ast,
    sections: [...ast.sections, { id: 'parts', heading: null, pageSetup: null, version: 1, nodes: opened.flatMap((o) => o.nodes) }],
  };
  const outcome = execute(view) as { warnings?: string[]; revisionIds?: number[] } | void;
  ast.nextChangeId = view.nextChangeId;

  const changed: string[] = [];
  for (const { part, original, dom, references, nodes } of opened) {
    if (nodes.every((node) => node.version === 1)) {
      zip.writeText(part, original);
      continue;
    }
    writePart(ast, parser, part, dom, references);
    changed.push(partName(part));
  }
  const warnings = [...(outcome?.warnings ?? [])];
  const kinds = [...new Set(changed)];
  if (kinds.length > 0) {
    const places = kinds.length === 1 ? kinds[0] : `${kinds.slice(0, -1).join(', ')} and ${kinds.at(-1)}`;
    // Where a count of replacements is given, it already holds these: a second sentence reads like more of them.
    const counted = warnings.findIndex((w) => /^Replaced \d+ occurrences /.test(w));
    if (counted >= 0) warnings[counted] = `${warnings[counted].replace(/\.$/, '')}, counting the ${places}.`;
    else warnings.push(`The change is also in the ${places}.`);
  }
  return { warnings, ...(outcome?.revisionIds?.length ? { revisionIds: outcome.revisionIds } : {}) };
}

/**
 * Runs a paragraph operation on a header or footer paragraph, when its id names one. Returns null when it does not: a body paragraph, or an id
 * that nothing has, goes the usual way.
 */
export function runOnHeaderFooterParagraph(
  op: BaseOperation,
  action: string,
  ast: DocumentAST,
  parser: DocxParser | undefined,
  execute: (view: DocumentAST) => unknown,
): PartRoute | null {
  if (!parser) return null;
  const fields = op as BaseOperation & Record<string, unknown>;
  if (!PART_ACTIONS.has(action)) {
    refuseNoteParagraph(fields, action, ast, parser);
    return null;
  }
  if (action === 'namedStyle' && fields['operation'] !== 'apply') return null;
  if (action === 'insert' && fields['type'] !== undefined && fields['type'] !== 'paragraph') return null;
  const named = namedIds(fields, action);
  if (named.length === 0 || named.some((id) => findNode(ast, id) !== undefined)) return null;
  const located = partOf(parser, named);
  if (!located) return runOnCellParagraph(action, ast, named, execute);
  // A note keeps its paragraphs: their text and look are edited.
  if (NOTE_PARTS.includes(located.part) && !IN_PLACE.has(action)) {
    throw new Error(`E_VALIDATION: '${action}' does not act on a footnote or endnote paragraph. Remedy: use replace, style, namedStyle or clearFormat.`);
  }

  // The ids of the paragraphs that are there stay with them, whatever the edit does to their positions.
  parser.pinHeaderFooterParagraphIds(located.part);
  const zip = parser.getZipAdapter();
  const dom = new DOMParser().parseFromString(zip.readText(located.part), 'text/xml');
  const paragraphs = Array.from(dom.getElementsByTagName('w:p'));
  const view: DocumentAST = {
    ...ast,
    sections: [{ ...(ast.sections[0] ?? { id: 'part', heading: null, pageSetup: null, version: 1 }), nodes: paragraphs.map((p, i) => standIn(located.ids[i] ?? `part_p_${i}`, p)) }],
  };

  // The cell of a table needs a paragraph to end with, so the last paragraph of a cell is not deleted: Word reports a cell without one as damaged.
  if (action === 'delete') {
    const doomed = new Set(named);
    const byId = new Map(located.ids.map((id, i) => [id, paragraphs[i]] as const));
    for (const id of named) {
      const cell = byId.get(id)?.parentNode as Element | null | undefined;
      if (!cell || cell.nodeName !== 'w:tc') continue;
      const rest = Array.from(cell.childNodes).filter((n) => n.nodeName === 'w:p' && ![...doomed].some((d) => byId.get(d) === n));
      if (rest.length === 0) {
        throw new Error(
          `E_VALIDATION: Cannot delete paragraph '${id}': it is the last paragraph of a table cell in ${located.part}, and a cell must keep one. Remedy: use replace with text "" to empty it, or delete the table.`
        );
      }
    }
  }

  const before = new Set(located.ids);
  const references = relationshipReferences(dom);
  const outcome = (execute(view)) as { warnings?: string[]; revisionIds?: number[] } | void;
  ast.nextChangeId = view.nextChangeId;
  writePart(ast, parser, located.part, dom, references);

  const warnings = [...(outcome?.warnings ?? [])];
  const now = [...parser.getHeaderFooterParagraphIds(), ...parser.getNoteParagraphIds()].find((p) => p.part === located.part)?.ids ?? [];
  const created = now.filter((id) => !before.has(id));
  if (created.length > 0) warnings.push(`New paragraph${created.length === 1 ? '' : 's'} in ${located.part}: id ${created.join(', ')}. Use ${created.length === 1 ? 'it' : 'them'} to edit ${created.length === 1 ? 'it' : 'them'} later.`);
  const sections = partUses(ast, parser).get(located.part)?.sections ?? [];
  if (sections.length > 1) {
    warnings.push(`${located.part} is shared by sections ${sections.slice(0, -1).join(', ')} and ${sections[sections.length - 1]}: the edit shows in all of them. To change one, give that section its own header first (headerFooter set with sectionIndex).`);
  }
  return { warnings, ...(outcome?.revisionIds?.length ? { revisionIds: outcome.revisionIds } : {}) };
}
