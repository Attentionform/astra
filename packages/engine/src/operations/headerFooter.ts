import { DocumentAST } from '../ast';
import { DocxParser } from '../parser';
import { toError } from '../errors';
import { sectionPosition } from './section-number';
import { BaseOperation } from './base';
import { HeaderFooterManipulator } from '../manipulators/header-footer';
import { XMLSerializer } from '@xmldom/xmldom';
import { DOMParser } from '../ooxml/dom-parser';
import { createWordElement } from '../ooxml/ns';
import { PPR_CHILD_ORDER, sortChildrenBySchema } from '../ooxml/schema-order';
import { trackPropertyChanges } from '../ooxml/property-tracker';
import { takeRevisionId } from '../ooxml/revision-ids';
import { SETTINGS_PART, settingsFlag } from '../ooxml/settings';
import { writeSettings } from './settings-part';
import { markParagraphMark, trackDeletedBlock, trackInsertedBlock, type RevisionContext } from '../ooxml/tracked-marks';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';
import { revisionStampOf, trackingRequested } from '../tracking-policy';
import { placeholderOf, preparePlaceholder, type PlaceholderMark } from './placeholder';
import { markPlaceholder } from './style';
import { visibleText } from '../ooxml/paragraph-text';
import { wordPartPath } from '../parser/rel-utils';

/**
 * Set or remove the content of a header or a footer (`action: 'headerFooter'`). `targetType` picks which, and `pageType` picks the first page, even pages or all the others.
 */
export interface HeaderFooterOperation extends BaseOperation {
  action: 'headerFooter';
  operation: 'set' | 'remove';
  targetType: 'header' | 'footer';
  pageType?: 'default' | 'first' | 'even';
  text?: string; // Content of the header/footer
  xmlContent?: string;
  sectionIndex?: number;
  alignment?: 'left' | 'center' | 'right';
  numberFormat?: string;
  /** The text of a header or footer that is a placeholder, so a person fills it: all of it, or the words of `match`. */
  placeholder?: unknown;
  match?: string;
}

/** A section with no margin at all is a cover that bleeds to the edge of the paper (`pageSetup` `bleed`): a header or footer is not wanted on it. */
function isFullBleed(sectPr: Element): boolean {
  const margins = sectPr.getElementsByTagName('w:pgMar')[0];
  return margins !== undefined && ['w:top', 'w:bottom', 'w:left', 'w:right'].every((side) => margins.getAttribute(side) === '0');
}

/** The sections that show a header or footer, counted from 0: every section but a full-bleed cover, or all of them when there is nothing else. */
export function pagedSections(parser: DocxParser): number[] {
  const sectPrs = parser.getSectPrElements();
  const all = sectPrs.map((_sectPr, index) => index);
  const paged = all.filter((index) => !isFullBleed(sectPrs[index]));
  return paged.length > 0 ? paged : all;
}

/** The part that a section itself names for these pages; a section without one shows that of the section before it. */
function ownPart(parser: DocxParser, index: number, targetType: string, pageType: string): string | undefined {
  const refs = Array.from(parser.getSectPrElements()[index]?.getElementsByTagName(`w:${targetType}Reference`) ?? []);
  const ref = refs.find((el) => (el.getAttribute('w:type') || 'default') === pageType);
  return ref?.getAttribute('r:id') ?? undefined;
}

/**
 * The sections to write when no `sectionIndex` is given: the first section after each cover, and every section that has a header or footer
 * of its own. The others show the one before them. A part that two sections share is written once.
 */
function sectionsToWrite(parser: DocxParser, targetType: string, pageType: string): number[] {
  const paged = pagedSections(parser);
  const written = new Set<string>();
  return paged.filter((index) => {
    const own = ownPart(parser, index, targetType, pageType);
    if (own === undefined) return !paged.includes(index - 1);
    if (written.has(own)) return false;
    written.add(own);
    return true;
  });
}

/** The words of the header or footer that a section names, or undefined when it names none. */
function ownText(ast: DocumentAST, parser: DocxParser, index: number, targetType: string, pageType: string): string | undefined {
  const rId = ownPart(parser, index, targetType, pageType);
  const target = rId ? ast.relationships[rId]?.target : undefined;
  if (!target) return undefined;
  const dom = new DOMParser().parseFromString(parser.getZipAdapter().readText(`word/${target.replace(/^\/?word\//, '')}`), 'text/xml');
  return visibleText(dom.documentElement as unknown as Element);
}

/** The header and footer references of every section. */
const pageReferences = (parser: DocxParser): Element[] =>
  parser.getSectPrElements().flatMap((sectPr) => ['w:headerReference', 'w:footerReference'].flatMap((tag) => Array.from(sectPr.getElementsByTagName(tag))));

/** Whether an operation writes or removes the header or footer of the even pages. Only then do the sections have to be listed. */
export function writesEvenPagePart(op: unknown): boolean {
  const { action, target, pageType, params } = op as { action?: string; target?: unknown; pageType?: unknown; params?: { pageType?: unknown } };
  return (params?.pageType ?? pageType) === 'even' && (action === 'headerFooter' || /^(header|footer)\b/.test(String(target ?? '')));
}

export const hasEvenPagePart = (parser: DocxParser): boolean => pageReferences(parser).some((ref) => ref.getAttribute('w:type') === 'even');

/**
 * Even-page headers and footers show only while the whole document has "different odd and even pages" on. An operation that writes
 * one switches it on, and removing the last one switches it off. Returns what the caller should know when it was switched on.
 */
export function followEvenPages(op: unknown, parser: DocxParser, ast: DocumentAST, hadEvenPart: boolean): string | undefined {
  const { operation } = op as { operation?: string };
  if (!writesEvenPagePart(op)) return undefined;
  const even = hasEvenPagePart(parser);
  const zip = parser.getZipAdapter();
  const on = settingsFlag(zip.readTextOrNull(SETTINGS_PART), 'w:evenAndOddHeaders');
  if (operation === 'remove') {
    // Only when this removal took the last one: a document may leave its even pages empty on purpose.
    if (on && hadEvenPart && !even) writeSettings(parser, ast, { evenAndOddHeaders: false });
    return undefined;
  }
  if (on || !even) return undefined;
  writeSettings(parser, ast, { evenAndOddHeaders: true });
  if (!pageReferences(parser).some((ref) => (ref.getAttribute('w:type') || 'default') === 'default')) return undefined;
  return 'Different odd and even pages is now on for the whole document, as in Word: the default header and footer show on odd pages only. Write each one that even pages need with pageType \'even\'.';
}

type HeaderFooterOutcome = { revisionIds: number[]; notTracked?: string; warnings?: string[] } | void;

export function executeHeaderFooter(op: HeaderFooterOperation, ast: DocumentAST, parser?: DocxParser): HeaderFooterOutcome {
  const pageType = op.pageType || 'default';
  const sectionCount = Math.max(parser?.getSectPrElements().length ?? 0, ast.sections.length, 1);
  const given = sectionPosition('headerFooter', op.sectionIndex, sectionCount);
  // A first-page header without a section is the document's first page, as before.
  if (given !== undefined || pageType === 'first' || !parser) return writeSection(op, ast, parser, given ?? 0);

  const sections = sectionsToWrite(parser, op.targetType, pageType);
  const texts = sections.map((index) => ownText(ast, parser, index, op.targetType, pageType));
  const revisionIds: number[] = [];
  let notTracked: string | undefined;
  for (const index of sections) {
    const done = writeSection(op, ast, parser, index);
    if (done) {
      revisionIds.push(...done.revisionIds);
      notTracked ??= done.notTracked;
    }
  }
  const differed = sections.filter((_index, i) => i > 0 && texts[i] !== undefined && texts[i] !== texts[0]).map((index) => index + 1);
  const warnings = differed.length === 0 ? [] : [
    `The ${op.targetType} of ${differed.length === 1 ? 'section' : 'sections'} ${differed.join(', ')} differed from that of section ${sections[0] + 1} and was ${op.operation === 'remove' ? 'removed' : 'replaced'} too. Pass sectionIndex to change one section only.`,
  ];
  if (revisionIds.length === 0 && warnings.length === 0 && notTracked === undefined) return;
  return { revisionIds, ...(notTracked === undefined ? {} : { notTracked }), ...(warnings.length ? { warnings } : {}) };
}

function writeSection(op: HeaderFooterOperation, ast: DocumentAST, parser: DocxParser | undefined, sectionIndex: number): { revisionIds: number[]; notTracked?: string } | void {
  const manipulator = new HeaderFooterManipulator(ast, parser);
  const pageType = op.pageType || 'default';
  const tracked = parser !== undefined && trackingRequested(op, ast.settings.trackChanges);
  const stamp = revisionStampOf(op, ast.settings.defaultAuthor);
  const ctx = { author: stamp.author, date: stamp.date, next: () => takeRevisionId(ast) };

  // The ids of the paragraphs that are there stay with them, whatever the edit does to their positions.
  if (parser) {
    const existing = manipulator.findPart({ targetType: op.targetType, pageType, sectionIndex });
    if (existing) parser.pinHeaderFooterParagraphIds(existing.partPath);
  }

  if (op.operation === 'remove') {
    if (tracked) {
      // Word keeps the header and marks its text deleted; rejecting brings the text back.
      const part = manipulator.findPart({ targetType: op.targetType, pageType, sectionIndex });
      if (part) return { revisionIds: markPartDeleted(parser!, ast, op.targetType, part, ctx) };
    }
    manipulator.removeHeaderFooter({
      targetType: op.targetType,
      pageType,
      sectionIndex
    });
  } else {
    if (tracked && op.alignment && op.text === undefined && op.xmlContent === undefined && !op.numberFormat) {
      // Only the alignment of an existing header or footer changes: each paragraph records its old properties (w:pPrChange).
      const part = manipulator.findPart({ targetType: op.targetType, pageType, sectionIndex });
      if (part) {
        const dom = new DOMParser().parseFromString(parser!.getZipAdapter().readText(part.partPath), 'text/xml');
        const { ids } = trackAlignment(dom, ctx, op.alignment);
        writePart(parser!, ast, op.targetType, part.rId, part.partPath, dom);
        return { revisionIds: ids };
      }
    }
    const mark = placeholderOf(op);
    if (mark && !parser) throw toError('E_VALIDATION', 'a placeholder in a header or footer needs the whole document', 'open the document from a file or a buffer.');
    if (mark && op.text === undefined) throw toError('E_VALIDATION', 'a placeholder in a header or footer needs text', 'give the text, with the words of the place in it, and match to name them.');
    if (op.match !== undefined && !mark) throw toError('E_VALIDATION', 'match belongs to a placeholder', 'add placeholder: true, or placeholder: {"name": "surname"}.');
    if (mark) preparePlaceholder(parser!, mark);
    const before = tracked ? snapshotParts(parser!) : null;
    const done = manipulator.setHeaderFooter({
      targetType: op.targetType,
      pageType,
      text: op.text,
      xmlContent: op.xmlContent,
      sectionIndex,
      alignment: op.alignment,
      numberFormat: op.numberFormat
    });
    if (mark) markPartPlaceholder(parser!, ast, op, done, mark, ctx.next);
    if (before) return { revisionIds: trackPartChange(parser!, ast, op.targetType, done, before.get(done.partPath) ?? null, ctx) };
  }
}

/** Marks the words of `match`, or the whole text, in the paragraph that a `set` wrote as a placeholder. */
function markPartPlaceholder(parser: DocxParser, ast: DocumentAST, op: HeaderFooterOperation, done: { rId: string; partPath: string }, mark: PlaceholderMark, nextId: () => number): void {
  const dom = new DOMParser().parseFromString(parser.getZipAdapter().readText(done.partPath), 'text/xml');
  const paragraph = Array.from(dom.getElementsByTagName('w:p')).find((p) => op.match === undefined || visibleText(p as unknown as Element).includes(op.match));
  if (!paragraph) throw toError('E_VALIDATION', `the ${op.targetType} has no words "${String(op.match).slice(0, 60)}" to make a placeholder`, 'name words that the text has.');
  markPlaceholder(paragraph as unknown as Element, `${op.targetType}`, mark, op.match === undefined ? {} : { match: op.match }, nextId);
  writePart(parser, ast, op.targetType, done.rId, done.partPath, dom);
}

/** Sets the alignment of every paragraph of a part, recording the old properties. */
function trackAlignment(dom: Document, ctx: RevisionContext, alignment: string): { ids: number[] } {
  const { ids } = trackPropertyChanges([dom.documentElement], ctx, () => {
    for (const p of Array.from(dom.getElementsByTagName('w:p'))) {
      let pPr = p.getElementsByTagName('w:pPr')[0];
      if (!pPr) { pPr = createWordElement(dom, 'w:pPr'); p.insertBefore(pPr, p.firstChild); }
      let jc = pPr.getElementsByTagName('w:jc')[0];
      if (!jc) { jc = createWordElement(dom, 'w:jc'); pPr.appendChild(jc); sortChildrenBySchema(pPr, PPR_CHILD_ORDER); }
      jc.setAttribute('w:val', alignment);
    }
  });
  return { ids };
}

const HEADER_FOOTER_PART = /^word\/(header|footer)\d*\.xml$/;

export function snapshotParts(parser: DocxParser): Map<string, string> {
  const zip = parser.getZipAdapter();
  const out = new Map<string, string>();
  for (const name of zip.entryNames?.() ?? []) if (HEADER_FOOTER_PART.test(name)) out.set(name, zip.readText(name));
  return out;
}

function writePart(parser: DocxParser, ast: DocumentAST, targetType: 'header' | 'footer', rId: string, partPath: string, dom: Document): void {
  declareParagraphIdNamespace(dom);
  parser.getZipAdapter().writeText(partPath, new XMLSerializer().serializeToString(dom));
  const map = targetType === 'header' ? ast.headers : ast.footers;
  if (map[rId]) map[rId] = { ...map[rId], xml: dom.documentElement };
}

/** A paragraph copied from another part carries `w14:paraId`: the part declares the namespace once, on its root, not on each paragraph. */
function declareParagraphIdNamespace(dom: Document): void {
  const root = dom.documentElement;
  if (!root || root.hasAttribute('xmlns:w14')) return;
  const carriesId = Array.from(root.getElementsByTagNameNS(W_NS, 'p')).some((p) => p.hasAttribute('w14:paraId'));
  if (carriesId) root.setAttributeNS('http://www.w3.org/2000/xmlns/', 'xmlns:w14', W14_NS);
}

const blocksOf = (root: Element): Element[] => Array.from(root.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).localName !== 'sectPr');

/** The text of a part was replaced or added to: new blocks are inserted, old blocks that are gone come back as deleted. */
export function trackPartChange(parser: DocxParser, ast: DocumentAST, targetType: 'header' | 'footer', done: { rId: string; partPath: string }, previous: string | null, ctx: RevisionContext): number[] {
  const zip = parser.getZipAdapter();
  const dom = new DOMParser().parseFromString(zip.readText(done.partPath), 'text/xml');
  const serializer = new XMLSerializer();
  const old = previous ? blocksOf(new DOMParser().parseFromString(previous, 'text/xml').documentElement) : [];
  const unmatched = old.map((el) => ({ el, xml: serializer.serializeToString(el), used: false }));
  const ids: number[] = [];
  for (const block of blocksOf(dom.documentElement)) {
    const xml = serializer.serializeToString(block);
    const same = unmatched.find((item) => !item.used && item.xml === xml);
    if (same) { same.used = true; continue; }
    ids.push(...trackInsertedBlock(block, ctx));
  }
  for (const item of unmatched.filter((entry) => !entry.used)) {
    const copy = dom.importNode(item.el, true) as Element;
    dom.documentElement.appendChild(copy);
    ids.push(...trackDeletedBlock(copy, ctx));
  }
  shiftTrailingInsertion(dom.documentElement);
  writePart(parser, ast, targetType, done.rId, done.partPath, dom);
  return ids;
}

/**
 * A part ends with a paragraph mark that cannot be removed. When the last paragraph is a new one, Word marks the mark of the
 * paragraph before it as inserted and leaves the last mark as it is, so that rejecting the insertion joins what is left into
 * the last paragraph.
 */
function shiftTrailingInsertion(root: Element): void {
  const blocks = blocksOf(root);
  const last = blocks[blocks.length - 1];
  const before = blocks[blocks.length - 2];
  const markOf = (p: Element | undefined): Element | undefined => {
    const pPr = p && Array.from(p.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === 'pPr');
    const rPr = pPr && Array.from(pPr.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === 'rPr');
    return rPr && Array.from(rPr.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === 'ins');
  };
  if (!last || !before || last.localName !== 'p' || before.localName !== 'p') return;
  const mark = markOf(last);
  if (!mark || markOf(before) || Array.from(before.getElementsByTagNameNS(W_NS, 'ins')).length) return;
  const id = Number(mark.getAttribute('w:id'));
  mark.parentNode!.removeChild(mark);
  // The last paragraph keeps the paragraph mark, so it keeps the layout of the paragraph it follows (Word copies it on Enter).
  const layout = Array.from(before.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === 'pPr');
  if (layout) {
    const copy = layout.cloneNode(true) as Element;
    for (const old of Array.from(copy.childNodes)) if (old.nodeType === 1 && (old as Element).localName === 'rPr') copy.removeChild(old);
    const had = Array.from(last.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === 'pPr');
    if (had) last.removeChild(had);
    last.insertBefore(copy, last.firstChild);
  }
  markParagraphMark(before, 'ins', id, mark.getAttribute('w:author') ?? '', mark.getAttribute('w:date') ?? '');
  // Rejecting joins what is left into the last paragraph, so that paragraph is the one that stays: it takes the id the
  // caller was given for the paragraph it replaces.
  const givenId = before.getAttributeNS(W14_NS, 'paraId') || before.getAttribute('w14:paraId');
  if (givenId) {
    before.removeAttributeNS(W14_NS, 'paraId');
    if (before.hasAttribute('w14:paraId')) before.removeAttribute('w14:paraId');
    last.removeAttributeNS(W14_NS, 'paraId');
    if (last.hasAttribute('w14:paraId')) last.removeAttribute('w14:paraId');
    last.setAttributeNS(W14_NS, 'w14:paraId', givenId);
  }
}

/** Every block of the part is marked deleted; the header or footer stays attached. */
function markPartDeleted(parser: DocxParser, ast: DocumentAST, targetType: 'header' | 'footer', part: { rId: string; partPath: string }, ctx: RevisionContext): number[] {
  const zip = parser.getZipAdapter();
  const dom = new DOMParser().parseFromString(zip.readText(part.partPath), 'text/xml');
  const ids: number[] = [];
  for (const block of blocksOf(dom.documentElement)) ids.push(...trackDeletedBlock(block, ctx));
  writePart(parser, ast, targetType, part.rId, part.partPath, dom);
  return ids;
}

// Shared header/footer targeting for field + insert ops.
//
// A page-number field placed in the body renders once where it sits; placed
// in a footer part it repeats on every page by construction. These helpers
// let field/insert ops route content into header/footer parts instead of the
// body. Body remains the default; only an explicit target changes routing.

export type HeaderFooterTarget = 'body' | 'header' | 'footer';
export type HeaderFooterTargetPageType = 'default' | 'first' | 'even';

export interface HeaderFooterTargetResolution {
  target: HeaderFooterTarget;
  pageType: HeaderFooterTargetPageType;
  sectionIndex: number;
}

const TARGET_VALUES: HeaderFooterTarget[] = ['body', 'header', 'footer'];
const PAGE_TYPE_VALUES: HeaderFooterTargetPageType[] = ['default', 'first', 'even'];

function targetError(message: string, remedy: string): Error {
  // Single envelope: text stays byte-identical (`E_VALIDATION: ... Remedy:
  // ...`), while `.code`/`.remedy` ride along for machine mapping.
  return toError('E_VALIDATION', message, remedy);
}

/**
 * Strips session-only `data-astra-id` tracking attributes from an element
 * subtree (in place, never throws). Header/footer parts persist verbatim,
 * so any surviving id fails schema validation at save.
 */
function stripSessionIds(root: Element): void {
  try {
    const stack: Element[] = [root];
    while (stack.length > 0) {
      const el = stack.pop() as Element;
      try {
        if (typeof el.removeAttribute === 'function') el.removeAttribute('data-astra-id');
      } catch {
        /* best-effort per node */
      }
      const kids = el.childNodes;
      for (let i = 0; i < kids.length; i++) {
        if (kids[i].nodeType === 1) stack.push(kids[i] as Element);
      }
    }
  } catch {
    /* stripping never blocks the append */
  }
}

/**
 * An insert without `sectionIndex` goes into the first section after a cover. A later section with a header or footer of its own does not
 * show it, and that is said.
 */
export function unreachedSectionWarnings(op: unknown, parser: DocxParser | undefined): string[] {
  const fields = op as { action?: string; target?: unknown; pageType?: unknown; sectionIndex?: unknown; params?: Record<string, unknown> };
  const pick = (key: 'target' | 'pageType' | 'sectionIndex'): unknown => fields.params?.[key] ?? fields[key];
  const target = pick('target');
  const pageType = String(pick('pageType') ?? 'default');
  if (!parser || (target !== 'header' && target !== 'footer') || pick('sectionIndex') !== undefined || pageType === 'first') return [];
  const [first, ...others] = sectionsToWrite(parser, target, pageType);
  const own = others.filter((index) => ownPart(parser, index, target, pageType) !== undefined).map((index) => index + 1);
  if (own.length === 0) return [];
  return [`This went into the ${target} of section ${first + 1}. ${own.length === 1 ? 'Section' : 'Sections'} ${own.join(', ')} ${own.length === 1 ? 'has its' : 'have their'} own: pass sectionIndex to add to one of them.`];
}

/**
 * Validates a header/footer target triple shared by field + insert ops.
 * Reads the already-extracted raw values (callers accept them flat or under
 * params). Undefined target means body. Anything else fails closed before
 * any mutation so a typo never lands content in the wrong store.
 */
export function resolveHeaderFooterTarget(
  opName: string,
  rawTarget: unknown,
  rawPageType?: unknown,
  rawSectionIndex?: unknown,
  parser?: DocxParser
): HeaderFooterTargetResolution {
  const target: HeaderFooterTarget = rawTarget === undefined || rawTarget === null || rawTarget === ''
    ? 'body'
    : String(rawTarget) as HeaderFooterTarget;
  if (!TARGET_VALUES.includes(target)) {
    throw targetError(
      `${opName} unknown target '${String(rawTarget)}'. Expected one of ${TARGET_VALUES.map((v) => `'${v}'`).join('|')}.`,
      `pass target:'body' (default), target:'header', or target:'footer' — e.g. { action:'field', operation:'insertPageNumber', target:'footer' }.`
    );
  }
  const pageType: HeaderFooterTargetPageType = rawPageType === undefined || rawPageType === null || rawPageType === ''
    ? 'default'
    : String(rawPageType) as HeaderFooterTargetPageType;
  if (!PAGE_TYPE_VALUES.includes(pageType)) {
    throw targetError(
      `${opName} unknown pageType '${String(rawPageType)}'. Expected one of 'default'|'first'|'even'.`,
      `pass pageType:'default' (every page), 'first' (first page only, needs titlePg), or 'even' (even pages).`
    );
  }
  let sectionIndex = 0;
  if (rawSectionIndex !== undefined && rawSectionIndex !== null && rawSectionIndex !== '') {
    const n = typeof rawSectionIndex === 'number' ? rawSectionIndex : Number(String(rawSectionIndex));
    if (!Number.isInteger(n) || n < 1) {
      throw targetError(
        `${opName} invalid sectionIndex '${String(rawSectionIndex)}'. Expected a positive integer (sections count from 1).`,
        `pass sectionIndex:1 for the first section; re-read the structure with inspect_document for more sections.`
      );
    }
    sectionIndex = n - 1; // callers count sections from 1; everything below counts from 0
  } else if (parser && target !== 'body' && pageType !== 'first') {
    sectionIndex = pagedSections(parser)[0] ?? 0;
  }
  return { target, pageType, sectionIndex };
}

export interface AppendToHeaderFooterOptions {
  targetType: 'header' | 'footer';
  pageType?: HeaderFooterTargetPageType;
  sectionIndex?: number;
}

/**
 * Appends already-built XML elements (w:p / w:tbl roots) to a header/footer
 * part, creating the part (rels, content-type, sectPr reference) when absent
 * and preserving existing part content when present. Returns the part
 * reference. Fails closed when there is no parser (parts live in the zip, so
 * a headless AST cannot persist them) or when the section does not exist.
 */
export function appendElementsToHeaderFooter(
  ast: DocumentAST,
  parser: DocxParser | undefined,
  elements: Element[],
  options: AppendToHeaderFooterOptions
): { rId: string; partPath: string } {
  const opName = 'header/footer append';
  const targetType = options.targetType;
  if (targetType !== 'header' && targetType !== 'footer') {
    throw targetError(
      `${opName} unknown targetType '${String(targetType)}'. Expected 'header' or 'footer'.`,
      `pass target:'header' or target:'footer'.`
    );
  }
  const pageType = options.pageType || 'default';
  if (pageType !== 'default' && pageType !== 'first' && pageType !== 'even') {
    throw targetError(
      `${opName} unknown pageType '${String(pageType)}'. Expected 'default', 'first' or 'even'.`,
      `pass pageType:'default', 'first', or 'even'.`
    );
  }
  const sectionIndex = options.sectionIndex || 0;
  if (!parser) {
    throw targetError(
      `${opName} to ${targetType} needs a parser-attached session (parts live in the document package).`,
      `run against an opened document (open_document first) instead of a headless AST, or use target:'body'.`
    );
  }
  if (!ast.sections[sectionIndex]) {
    throw targetError(
      `${opName} sectionIndex ${sectionIndex + 1} is out of range (document has ${ast.sections.length} section(s)).`,
      `pass sectionIndex in [1, ${ast.sections.length}], counting from 1; re-read the structure with inspect_document.`
    );
  }
  if (elements.length === 0) {
    throw targetError(
      `${opName} received no content elements.`,
      `pass at least one paragraph element to append.`
    );
  }

  // Header/footer parts persist verbatim: unlike word/document.xml (whose
  // session ids the save path strips), any `data-astra-id` here reaches the
  // schema validator and fails the save. Strip session-only tracking ids
  // from the appended subtrees up front so insert/field writes into these
  // parts save VALID instead of dying at the validator-gated save.
  for (const el of elements) {
    stripSessionIds(el);
  }

  const relType = targetType === 'header'
    ? 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header'
    : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer';
  const partRe = targetType === 'header' ? /(?:^|\/)header\d+\.xml$/ : /(?:^|\/)footer\d+\.xml$/;

  // Scope the part lookup to this section's sectPr so a first/even variant
  // never hijacks the default part (mirrors the manipulator's scoped lookup).
  let existingRId: string | null = null;
  try {
    const sectPrs = parser.getSectPrElements() ?? [];
    const sectPr = sectPrs.length > sectionIndex ? sectPrs[sectionIndex] : null;
    if (sectPr) {
      const refTag = targetType === 'header' ? 'w:headerReference' : 'w:footerReference';
      for (const ref of Array.from(sectPr.getElementsByTagName(refTag))) {
        if ((ref.getAttribute('w:type') || 'default') === pageType) {
          existingRId = ref.getAttribute('r:id') || (ref as Element).getAttribute('id');
          break;
        }
      }
    }
  } catch { existingRId = null; }

  const zip = parser.getZipAdapter();
  if (existingRId && ast.relationships[existingRId]) {
    const rel = ast.relationships[existingRId];
    if (rel.type === relType && partRe.test(rel.target)) {
      const partPath = wordPartPath(rel.target);
      if (zip.hasFile(partPath)) {
        parser?.pinHeaderFooterParagraphIds(partPath);
        const partDom = new DOMParser().parseFromString(zip.readText(partPath), 'text/xml');
        const root = partDom.documentElement;
        const expectedRoot = targetType === 'header' ? 'w:hdr' : 'w:ftr';
        if (!root || root.tagName !== expectedRoot) {
          throw targetError(
            `${opName} existing ${targetType} part '${partPath}' has unexpected root '<${root ? root.tagName : 'none'}>'.`,
            `repair or remove the corrupt ${targetType} part (or set it fresh via headerFooter set) and retry.`
          );
        }
        for (const el of elements) {
          let imported: Element = el;
          try {
            if (typeof (partDom as Document).importNode === 'function') {
              imported = (partDom as Document).importNode(el, true) as Element;
            }
          } catch {
            imported = el;
          }
          root.appendChild(imported);
        }
        declareParagraphIdNamespace(partDom);
        zip.writeText(partPath, new XMLSerializer().serializeToString(partDom));
        const targetMap = targetType === 'header' ? ast.headers : ast.footers;
        targetMap[existingRId] = { type: pageType, xml: partDom.documentElement };
        return { rId: existingRId, partPath };
      }
    }
  }

  // No reusable part: build a full part document embedding the new nodes and
  // let the manipulator wire rels, content-type, sectPr reference, and map.
  const expectedRoot = targetType === 'header' ? 'w:hdr' : 'w:ftr';
  const shell =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<${expectedRoot} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"` +
    ` xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `</${expectedRoot}>`;
  const shellDom = new DOMParser().parseFromString(shell, 'text/xml');
  const shellRoot = shellDom.documentElement;
  for (const el of elements) {
    let imported: Element = el;
    try {
      if (typeof (shellDom as Document).importNode === 'function') {
        imported = (shellDom as Document).importNode(el, true) as Element;
      }
    } catch {
      imported = el;
    }
    shellRoot.appendChild(imported);
  }
  const manipulator = new HeaderFooterManipulator(ast, parser);
  return manipulator.setHeaderFooter({
    targetType,
    pageType,
    xmlContent: new XMLSerializer().serializeToString(shellDom),
    sectionIndex
  });
}

