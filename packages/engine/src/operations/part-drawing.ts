/**
 * A table or a picture that goes into a header or footer: `insert` (`type:"table"`, `type:"image"`) and `image` (`insert`) with
 * `target:"header"` or `"footer"`, and `pageType` and `sectionIndex` as `headerFooter` takes them.
 *
 * The executor of the body runs on an empty stand-in, with the page of the section, and what it made is then moved into the part.
 * A picture's relationship moves with it, from the main document to the part.
 */
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import type { DocumentAST, Node, Section } from '../ast';
import { toError } from '../errors';
import { createWordElement } from '../ooxml/ns';
import type { DocxParser } from '../parser';
import type { BaseOperation } from './base';
import { appendElementsToHeaderFooter, pagedSections, resolveHeaderFooterTarget } from './headerFooter';
import { decodeImageBytes, declareImageType } from './image';
import { wordPartPath } from '../parser/rel-utils';

const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

type Fields = Record<string, unknown>;

/** The relationships part of a part: `word/header1.xml` has `word/_rels/header1.xml.rels`. */
const relsOf = (part: string): string => part.replace(/([^/]+)$/, '_rels/$1.rels');

/** Picture ids count through the whole document, its headers and footers included. */
function renumberDrawings(parser: DocxParser, elements: Element[]): void {
  let highest = parser.highestHeaderFooterDrawingId();
  for (const el of Array.from(parser.getDocumentDom()?.getElementsByTagName('wp:docPr') ?? [])) highest = Math.max(highest, Number(el.getAttribute('id')) || 0);
  for (const element of elements) {
    for (const docPr of Array.from(element.getElementsByTagName('wp:docPr'))) {
      const id = String(++highest);
      docPr.setAttribute('id', id);
      for (const inner of Array.from(element.getElementsByTagName('pic:cNvPr'))) inner.setAttribute('id', id);
    }
  }
}

/** Moves the picture relationships that the elements name from the main document to the part, and writes the picture files. */
function moveRelationships(ast: DocumentAST, parser: DocxParser, part: string, partRoot: Element, rIds: string[]): void {
  const zip = parser.getZipAdapter();
  const path = relsOf(part);
  const xml = zip.readTextOrNull(path) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${RELS_NS}"></Relationships>`;
  const rels = new DOMParser().parseFromString(xml, 'text/xml');
  const taken = new Set(Array.from(rels.getElementsByTagName('Relationship')).map((el) => el.getAttribute('Id')));
  for (const rId of rIds) {
    const rel = ast.relationships[rId];
    if (!rel) continue;
    let id = rId;
    for (let n = 1; taken.has(id); n++) id = `${rId}_${n}`;
    taken.add(id);
    const made = rels.createElementNS(RELS_NS, 'Relationship');
    made.setAttribute('Id', id);
    made.setAttribute('Type', rel.type);
    made.setAttribute('Target', rel.target);
    rels.documentElement.appendChild(made);
    delete ast.relationships[rId];
    const file = rel.target.replace(/^media\//, '');
    const bytes = ast.mediaFiles?.[file];
    if (bytes) {
      zip.writeBuffer(wordPartPath(rel.target), bytes);
      const { ext, contentType } = decodeImageBytes(Buffer.from(bytes));
      declareImageType(zip, ext, contentType);
    }
    if (id !== rId) for (const blip of Array.from(partRoot.getElementsByTagName('a:blip'))) if (blip.getAttribute('r:embed') === rId) blip.setAttribute('r:embed', id);
  }
  zip.writeText(path, new XMLSerializer().serializeToString(rels));
}

/**
 * Moves the link relationships made since `before` from the main document to the part that holds the links: a part reads its own
 * relationships only.
 */
function moveLinks(ast: DocumentAST, parser: DocxParser, part: string, roots: readonly Element[], before: ReadonlySet<string>): boolean {
  const made = Object.keys(ast.relationships).filter((id) => !before.has(id) && ast.relationships[id].type.endsWith('/hyperlink'));
  if (!made.length) return false;
  const zip = parser.getZipAdapter();
  const path = relsOf(part);
  const xml = zip.readTextOrNull(path) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${RELS_NS}"></Relationships>`;
  const rels = new DOMParser().parseFromString(xml, 'text/xml');
  const taken = new Set(Array.from(rels.getElementsByTagName('Relationship')).map((el) => el.getAttribute('Id')));
  const mainPath = 'word/_rels/document.xml.rels';
  const main = zip.hasFile(mainPath) ? new DOMParser().parseFromString(zip.readText(mainPath), 'text/xml') : undefined;
  const links = roots.flatMap((root) => [root, ...Array.from(root.getElementsByTagName('*'))]).filter((el) => el.tagName === 'w:hyperlink');
  for (const rId of made) {
    const rel = ast.relationships[rId];
    let id = rId;
    for (let n = 1; taken.has(id); n++) id = `${rId}_${n}`;
    taken.add(id);
    const written = rels.createElementNS(RELS_NS, 'Relationship');
    written.setAttribute('Id', id);
    written.setAttribute('Type', rel.type);
    written.setAttribute('Target', rel.target);
    written.setAttribute('TargetMode', 'External');
    rels.documentElement.appendChild(written);
    delete ast.relationships[rId];
    for (const el of Array.from(main?.getElementsByTagName('Relationship') ?? [])) if (el.getAttribute('Id') === rId) el.parentNode?.removeChild(el);
    if (id !== rId) for (const link of links) if (link.getAttribute('r:id') === rId) link.setAttribute('r:id', id);
  }
  zip.writeText(path, new XMLSerializer().serializeToString(rels));
  if (main) zip.writeText(mainPath, new XMLSerializer().serializeToString(main));
  return true;
}

/**
 * Runs the insert of a table or picture whose target is a header or footer. Returns null for any other operation.
 */
export function runDrawingInPart(
  op: BaseOperation,
  ast: DocumentAST,
  parser: DocxParser | undefined,
  execute: (view: DocumentAST, call: Fields) => unknown
): { warnings: string[]; revisionIds?: number[] } | null {
  const fields = op as unknown as Fields;
  const params = (fields['params'] ?? {}) as Fields;
  const pick = (key: string): unknown => params[key] ?? fields[key];
  const action = fields['action'];
  const type = pick('type') ?? (pick('headers') || pick('rows') ? 'table' : undefined);
  const picture = (action === 'image' && fields['operation'] === 'insert') || (action === 'insert' && type === 'image');
  if (!picture && !(action === 'insert' && type === 'table')) return null;
  const target = pick('target');
  if (target !== 'header' && target !== 'footer') return null;
  if (!parser) throw toError('E_VALIDATION', `insert to ${target} needs an opened document`, 'open the document first.');
  const where = resolveHeaderFooterTarget(String(action), target, pick('pageType'), pick('sectionIndex'), parser);
  const section = ast.sections[where.sectionIndex] as Section | undefined;
  if (!section) {
    throw toError('E_VALIDATION', `sectionIndex ${where.sectionIndex + 1} is out of range (the document has ${ast.sections.length} section(s))`, `pass sectionIndex from 1 to ${ast.sections.length}.`);
  }

  const dom = new DOMParser().parseFromString('<w:body xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p/></w:body>', 'text/xml');
  const holder = dom.documentElement.firstChild as Element;
  const standIn = {
    id: 'part_anchor',
    type: 'paragraph',
    xml: holder,
    metadata: { text: '', hasCitation: false, hasComment: false, hasBookmark: false, hasTrackedChanges: false, hasEquation: false, hasField: false, hasImage: false, hasHyperlink: false },
    version: 1,
    checksum: '',
  } as Node;
  const view: DocumentAST = { ...ast, sections: [{ ...section, nodes: [standIn] }] };
  const call: Fields = { ...fields, ...params, anchor: standIn.id, position: 'after' };
  for (const key of ['params', 'target', 'pageType', 'sectionIndex']) delete call[key];
  const before = new Set(Object.keys(ast.relationships));
  const outcome = execute(view, call) as { warnings?: string[]; revisionIds?: number[] } | void;
  // The stand-in view is a copy: the revision ids it handed out are taken for the whole document.
  ast.nextChangeId = view.nextChangeId;

  const made = view.sections[0].nodes.filter((node) => node !== standIn).map((node) => node.xml as Element);
  for (const element of made) {
    for (const el of [element, ...Array.from(element.getElementsByTagName('*'))]) el.removeAttribute('data-astra-id');
    if (picture) {
      // The header is as tall as its paragraphs: the picture's own has no space round it.
      for (const spacing of Array.from(element.getElementsByTagName('w:spacing'))) {
        spacing.setAttribute('w:before', '0');
        spacing.setAttribute('w:after', '0');
      }
    }
  }
  renumberDrawings(parser, made);
  const rIds = Object.keys(ast.relationships).filter((id) => !before.has(id) && ast.relationships[id].type === IMAGE_REL);
  // A part ends with a paragraph, and two tables with none between them are one table to Word.
  const last = made[made.length - 1];
  if (last?.localName === 'tbl') made.push(createWordElement(last.ownerDocument!, 'w:p'));
  const written = appendElementsToHeaderFooter(ast, parser, made, { targetType: where.target as 'header' | 'footer', pageType: where.pageType, sectionIndex: where.sectionIndex });
  const links = Object.keys(ast.relationships).some((id) => !before.has(id) && ast.relationships[id].type.endsWith('/hyperlink'));
  if (rIds.length || links) {
    const map = where.target === 'header' ? ast.headers : ast.footers;
    const zip = parser.getZipAdapter();
    const part = new DOMParser().parseFromString(zip.readText(written.partPath), 'text/xml');
    if (rIds.length) moveRelationships(ast, parser, written.partPath, part.documentElement, rIds);
    moveLinks(ast, parser, written.partPath, [part.documentElement], before);
    zip.writeText(written.partPath, new XMLSerializer().serializeToString(part));
    if (map[written.rId]) map[written.rId] = { ...map[written.rId], xml: part.documentElement };
  }
  const warnings = [...((outcome && outcome.warnings) || [])];
  if (type === 'table') {
    const address = addressOfLastTable(parser, written.partPath, where.target, where.pageType);
    warnings.push(`The table is ${address}; a table or style operation takes that address, and ${address}:r1c1 for a cell.`);
  }
  if (pick('anchor') !== undefined) warnings.push(`anchor is not used for the ${target}: the insert goes after what the ${target} has.`);
  return { warnings, ...(outcome && outcome.revisionIds?.length ? { revisionIds: outcome.revisionIds } : {}) };
}

/** `header:table:1` or `footer.first:table:2`, with an optional cell such as `:r1c2`, or a row, column or block of cells. */
const PART_TABLE = /^(header|footer)(?:\.(default|first|even))?:table:([1-9]\d*)((?::r\d+c\d+(?::p\d+)?|:r\d+c\d+-r\d+c\d+|:r\d+|:c\d+)?)$/;

/** The address of the last table of a part, for the note of the insert that made it. */
function addressOfLastTable(parser: DocxParser, partPath: string, kind: string, pageType: string): string {
  const root = new DOMParser().parseFromString(parser.getZipAdapter().readText(partPath), 'text/xml').documentElement;
  const count = Array.from(root.childNodes).filter((n) => (n as Element).localName === 'tbl').length;
  return `${kind}${pageType === 'default' ? '' : `.${pageType}`}:table:${count}`;
}

/** The part that the first section with this kind of header or footer for these pages uses. */
function partNamed(ast: DocumentAST, parser: DocxParser, kind: string, pageType: string): { part: string; rId: string; section: number } | undefined {
  // The sections that show a header come first: a cover's empty one is not where a table was put.
  const paged = pagedSections(parser);
  const sectPrs = [...parser.getSectPrElements().entries()].sort(([a], [b]) => Number(paged.includes(b)) - Number(paged.includes(a)));
  for (const [index, sectPr] of sectPrs) {
    for (const ref of Array.from(sectPr.getElementsByTagName(`w:${kind}Reference`))) {
      if ((ref.getAttribute('w:type') || 'default') !== pageType) continue;
      const rId = ref.getAttribute('r:id') ?? '';
      const rel = ast.relationships[rId];
      if (rel) return { part: `word/${rel.target.replace(/^\/?word\//, '')}`, rId, section: index };
    }
  }
  return undefined;
}

/**
 * Runs `table`, `style`, `clearFormat`, `namedStyle` or `replace` on a table of a header or footer, named `header:table:1` (with `:r1c2`
 * for a cell). Returns null when the target is not such an address.
 */
export function runOnPartTable(
  op: BaseOperation,
  ast: DocumentAST,
  parser: DocxParser | undefined,
  execute: (view: DocumentAST, call: BaseOperation) => unknown
): { warnings: string[]; revisionIds?: number[] } | null {
  const fields = op as unknown as Fields;
  const params = (fields['params'] ?? {}) as Fields;
  const target = params['target'] ?? fields['target'];
  const address = typeof target === 'string' ? PART_TABLE.exec(target) : null;
  if (!address || !parser) return null;
  const [, kind, pageType = 'default', number, cell] = address;
  const found = partNamed(ast, parser, kind, pageType);
  const zip = parser.getZipAdapter();
  if (found) parser.pinHeaderFooterParagraphIds(found.part);
  const dom = found ? new DOMParser().parseFromString(zip.readText(found.part), 'text/xml') : undefined;
  const tables = Array.from(dom?.documentElement.childNodes ?? []).filter((n): n is Element => (n as Element).localName === 'tbl');
  const table = tables[Number(number) - 1];
  if (!found || !dom || !table) {
    throw toError('E_VALIDATION', `there is no ${target}: the ${pageType === 'default' ? '' : `${pageType}-page `}${kind} has ${tables.length} table(s)`, `insert one with { action:'insert', type:'table', target:'${kind}', pageType:'${pageType}', rows }.`);
  }
  const id = 't_part';
  const node = {
    id,
    type: 'table',
    xml: table,
    metadata: { text: '', hasCitation: false, hasComment: false, hasBookmark: false, hasTrackedChanges: false, hasEquation: false, hasField: false, hasImage: false, hasHyperlink: false },
    version: 1,
    checksum: '',
  } as Node;
  const section = ast.sections[found.section] ?? ast.sections[0];
  const view: DocumentAST = { ...ast, sections: [{ ...section, nodes: [node] }] };
  const call: Fields = { ...fields, target: `${id}${cell}` };
  if (params['target'] !== undefined) call['params'] = { ...params, target: `${id}${cell}` };
  // Messages name the table as the caller did, not by the id of the stand-in.
  const named = (text: string): string => text.split(id).join(`${kind}${pageType === 'default' ? '' : `.${pageType}`}:table:${number}`);
  let outcome: { warnings?: string[]; revisionIds?: number[] } | void;
  const before = new Set(Object.keys(ast.relationships));
  try {
    outcome = execute(view, call as unknown as BaseOperation) as typeof outcome;
  } catch (error) {
    if (error instanceof Error) error.message = named(error.message);
    throw error;
  }
  ast.nextChangeId = view.nextChangeId;
  for (const el of [table, ...Array.from(table.getElementsByTagName('*'))]) el.removeAttribute('data-astra-id');
  if (moveLinks(ast, parser, found.part, [table], before) && !dom.documentElement.hasAttribute('xmlns:r')) {
    dom.documentElement.setAttributeNS('http://www.w3.org/2000/xmlns/', 'xmlns:r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships');
  }
  if (!dom.documentElement.hasAttribute('xmlns:w14') && Array.from(dom.documentElement.getElementsByTagName('w:p')).some((p) => p.hasAttribute('w14:paraId'))) {
    dom.documentElement.setAttributeNS('http://www.w3.org/2000/xmlns/', 'xmlns:w14', 'http://schemas.microsoft.com/office/word/2010/wordml');
  }
  zip.writeText(found.part, new XMLSerializer().serializeToString(dom));
  parser.pinHeaderFooterParagraphIds(found.part);
  const map = kind === 'header' ? ast.headers : ast.footers;
  if (map[found.rId]) map[found.rId] = { ...map[found.rId], xml: dom.documentElement };
  return { warnings: ((outcome && outcome.warnings) || []).map(named), ...(outcome && outcome.revisionIds?.length ? { revisionIds: outcome.revisionIds } : {}) };
}
