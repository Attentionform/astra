import { textWithMath } from '../ooxml/math-text';
import { anchorLoneFormula, appendRunText } from '../ooxml/paragraph-text';
import { placeholderOf } from './placeholder';
import { prependCheckbox } from './checkbox';
import { readInsertTableLook, tableSizeOn } from './insert-table-look';
import { setTableIndent } from './table-layout';
import { blockPlacementAnchor } from '../ooxml/toc-wrapper';
import { marked } from 'marked';
import { DocumentAST, Node, Section, calculateNodeChecksumSync } from '../ast';
import { linkColourOf, linkUnderlineOf } from './link-colour';
import { BaseOperation, createTextElement, validateVersion } from './base';
import { requireCharacterStyle, requireParagraphStyle } from './namedStyle';
import { applyCharacterStyle, markPlaceholder } from './style';
import { XMLSerializer } from '@xmldom/xmldom';
import { DOMParser } from '../ooxml/dom-parser';
import * as crypto from 'crypto';
import { DocxParser, isValidParaId, W14_NS, upsertSectPrChild } from '../parser';
import { insertIntoSection, pendingSectionId } from '../parser/sections';
import { textWidthTwipsOf } from './chart-size';
import { executeTable } from './table';
import { executeSection } from './section';
import type { StyleGuideConfig } from '../style-guide/types';
import { createWordElement } from '../ooxml/ns';
import { allocateNextBookmarkId, allocateSafeHyperlinkRId } from '../manipulators/relationships';
import { requireTwips } from '../operation-schema';
import { resolveRevisionStamp } from '../ooxml/track-changes-emitter';
import { appendInSchemaOrder, generateValidParaId, sortChildrenBySchema, PPR_CHILD_ORDER, RPR_CHILD_ORDER, TBLPR_CHILD_ORDER } from '../ooxml/schema-order';
import { assertNoXxe, auditExternalRelTarget } from '../ooxml/xxe-guard';
import { resolveReproducibleMode } from '../zip-hardening';
import { appendPoint, rememberAfter } from './after-point';
import { appendElementsToHeaderFooter, resolveHeaderFooterTarget } from './headerFooter';
import { toError } from '../errors';
import { HYPERLINK_REL_TYPE } from './hyperlink';
import { blockCodeFont, inlineCodeFont } from '../compose/constants';
import { fitTable } from './table-fit';
import { inlineTag, unescapeMarkedText } from '../compose/text-spans';
import { REVISION_TAGS, takeRevisionId } from '../ooxml/revision-ids';
import { trackInsertedBlock } from '../ooxml/tracked-marks';
import { trackingRequested } from '../tracking-policy';
import { requireColour } from './colour';
import { relationshipsRoot, createRelationshipElement } from '../ooxml/relationships-dom';
import { lexInlineMarkdown } from '../compose/math-extensions';
import { latexToOmmlElement } from '../ooxml/omml';
import { assertSafeLatex } from './equation';

/**
 * Add a paragraph, a table, a divider, a page break, a section break or raw XML before or after a node (`action: 'insert'`). `anchor` is the node and `position` says on which side.
 */
export interface InsertOperation extends BaseOperation {
  action: 'insert';
  type: 'paragraph' | 'pageBreak' | 'sectionBreak' | 'table' | 'xml' | 'divider' | 'horizontalRule';
  anchor: string;
  position: 'before' | 'after';
  /** Attribution for a tracked insert (trackChanges:true). */
  author?: string;
  date?: string;
  text?: string;
  /** type paragraph: read `text` as inline Markdown with `\\(formulas\\)`, as a table cell does. Without it the text is written as typed. */
  markdown?: boolean;
  xml?: string;
  id?: string;
  headers?: CellContent[];
  rows?: CellContent[][];
  cellPadding?: number | { top?: number; bottom?: number; left?: number; right?: number };
  // R-42: table caption args, honored by the table caption path
  // (operations/table.ts setCaption) after the table is placed.
  captionText?: string;
  /** With `captionText` of a table: numbers the caption with a field, citable by this name. */
  label?: string;
  /** With `label`: the number the caption takes. */
  startAt?: number;
  captionPosition?: string;
  /**
   * Table inserts only. Keep every row on one page, with the header row repeated on each page and each row kept with the next. An explicit value wins, then the guide's `tables.keepTogether`,
   * and then the built-in behaviour, which keeps rows whole and repeats the header. The value may be given at the top level or in `params`; `params` wins.
   */
  keepTogether?: boolean;
  /** Paragraph inserts only: a character style of the document for all of the new text. */
  characterStyle?: string;
  style?: string;
  /** Table inserts only. Make the text of the header row bold. An explicit value wins (`params` over the top level), then the guide's `tables.headerBold`, and then bold. */
  headerBold?: boolean;
  trackChanges?: boolean;
  color?: string;
  thickness?: number; // eighths of a point: 8 = 1pt, 12 = 1.5pt, 24 = 3pt
  lineStyle?: 'single' | 'double' | 'dashed' | 'dotted' | 'thick' | 'wave' | string;
  spacingBefore?: number | string; // twips, or points as "12pt"
  spacingAfter?: number | string;  // twips, or points as "12pt"
  breakType?: 'nextPage' | 'nextColumn' | 'continuous' | 'evenPage' | 'oddPage' | string;
  columns?: number; // sectionBreak: columns of the section after the break
  spacing?: number; // twips between those columns
  // Destination store: 'body' (default) or a repeating 'header'/'footer'
  // part. Paragraph-style content only; other types fail closed for
  // header/footer targets. Anchor/position are ignored there (appends in
  // call order). Accepts flat or params-nested values.
  target?: 'body' | 'header' | 'footer';
  pageType?: 'default' | 'first' | 'even';
  sectionIndex?: number;
  // Legacy flat aliases honored alongside `type` (mirrors table.ts pick).
  insertType?: string;
  paragraphType?: string;
  nodeType?: string;
  params?: Record<string, unknown>;
}

// Module-level counter so generated ids stay unique even within the same millisecond.
let generatedIdSeq = 0;

const XMLNS_NS = 'http://www.w3.org/2000/xmlns/';

function isInsertReproducible(): boolean {
  try {
    return resolveReproducibleMode(undefined);
  } catch {
    return true;
  }
}

function insertHash8(input: string): string {
  try {
    return crypto.createHash('sha256').update(input).digest('hex').slice(0, 8);
  } catch {
    return '00000000';
  }
}

/**
 * The ids of the body blocks, and those added to it. An insert asks for one or two, so the blocks are walked for the
 * first few questions: putting every id into a set for each insert cost the square of the document.
 *
 * @internal
 */
export function idsInUse(ast: DocumentAST): IdsInUse {
  const added = new Set<string>();
  let all: Set<string> | null = null;
  let asked = 0;
  const has = (id: string): boolean => {
    if (added.has(id)) return true;
    if (!all && ++asked <= 4) return ast.sections.some((s) => s.nodes.some((n) => n.id === id));
    all ??= new Set(ast.sections.flatMap((s) => s.nodes.map((n) => n.id)));
    return all.has(id);
  };
  return { has, add: (id) => void added.add(id) };
}

type IdsInUse = { has: (id: string) => boolean; add: (id: string) => void };

function mintInsertId(seed: string, live: IdsInUse, prefix: string): string {
  if (!isInsertReproducible()) return `${prefix}_${Date.now()}_${++generatedIdSeq}`;
  const base = `${prefix}_${insertHash8(seed)}`;
  let candidate = base;
  let n = 2;
  while (live.has(candidate)) candidate = `${base}_${n++}`;
  return candidate;
}

/** What a cell of a new table takes: its text, or a list with one text for each paragraph. */
export type CellContent = string | string[];
const paragraphsIn = (cell: CellContent): string[] => (Array.isArray(cell) ? cell.map(String) : [String(cell)]);
const cellWords = (cell: CellContent): string => paragraphsIn(cell).join(' ');
/** The longest paragraph of a cell, which the column widths are fitted to. */
const longestLine = (cell: CellContent): string => paragraphsIn(cell).map(asShown).reduce((a, b) => (b.length > a.length ? b : a), '');
/** A cell's text with each formula cut down to about what it shows, so its source does not widen the column. */
const asShown = (text: string): string =>
  text.replace(/\\\((.*?)\\\)/g, (_whole, latex: string) => latex.replace(/\\(?:mathrm|mathbf|mathit|mathsf|mathbb|mathcal|mathfrak|boldsymbol|text|operatorname|left|right|begin\{[^}]*\}|end\{[^}]*\})/g, '').replace(/\\[A-Za-z]+/g, 'x').replace(/[{}_^\\ ]/g, ''));

function deriveInsertSeed(op: InsertOperation): string {
  if (op.id) return op.id;
  const parts = [
    op.anchor || '',
    op.position || '',
    op.type || 'paragraph',
    op.text || '',
    op.xml || '',
    op.breakType || '',
    op.color || '',
    op.thickness !== undefined ? String(op.thickness) : '',
    op.lineStyle || '',
    (op.headers || []).map(cellWords).join(','),
    (op.rows || []).map((r) => r.map(cellWords).join(',')).join(';'),
  ];
  return parts.join('|');
}

// Mints a valid w14:paraId on the insert root and its w:p descendants that
// lack one, so inserted paragraphs carry a reload-surviving identity from
// creation and later snapshot restores round-trip byte-identically.
// A caller-supplied valid id is preserved ONLY when it does not collide with
// the live-document used set (or an earlier root of the same fragment); on
// collision a fresh id is minted so no two paragraphs ever share an identity.
// Minted ids are loop-guarded against every valid id already present in the
// live document.
export function stampMissingParaIds(root: Element, doc: Document, seed?: string, usedSet?: Set<string>): void {
  const used = usedSet || new Set<string>();
  if (!usedSet) {
    const allParas = doc.getElementsByTagName('w:p');
    for (let i = 0; i < allParas.length; i++) {
      const v = (allParas[i] as unknown as Element).getAttribute?.('w14:paraId');
      if (v && isValidParaId(v)) used.add(v.toUpperCase());
    }
  }
  const targets: Element[] = [];
  if ((root as Element).tagName === 'w:p') targets.push(root);
  const descendants = (root as Element).getElementsByTagName?.('w:p');
  if (descendants) {
    for (let i = 0; i < descendants.length; i++) {
      const el = descendants[i] as unknown as Element;
      if (el !== root) targets.push(el);
    }
  }
  let minted = false;
  for (let tIdx = 0; tIdx < targets.length; tIdx++) {
    const p = targets[tIdx];
    const v = p.getAttribute('w14:paraId');
    if (v && isValidParaId(v)) {
      const upper = v.toUpperCase();
      if (!used.has(upper)) {
        used.add(upper);
        continue;
      }
      // Collision with a live-document id or an earlier fragment root:
      // fall through and mint a fresh identity instead of duplicating.
    }
    let id: string;
    let attempt = 0;
    do {
      if (seed) {
        id = generateValidParaId(`${seed}:${tIdx}`, attempt);
      } else if (isInsertReproducible()) {
        id = generateValidParaId(`insert-fallback:${tIdx}`, attempt);
      } else {
        id = generateValidParaId();
      }
      attempt++;
    } while (used.has(id));
    used.add(id);
    p.setAttributeNS(W14_NS, 'w14:paraId', id);
    minted = true;
  }
  if (minted) {
    const docRoot = doc.documentElement;
    if (docRoot && !docRoot.hasAttribute('xmlns:w14')) {
      docRoot.setAttributeNS(XMLNS_NS, 'xmlns:w14', W14_NS);
    }
  }
}

export class InsertValidationError extends Error {
  readonly code = 'E_VALIDATION' as const;
  readonly remedy: string;
  readonly retryable = false as const;

  constructor(message: string, remedy: string) {
    super(`E_VALIDATION: ${message}. Remedy: ${remedy}`);
    this.name = 'InsertValidationError';
    this.remedy = remedy;
    Object.setPrototypeOf(this, InsertValidationError.prototype);
  }
}

const ALLOWED_OOXML_PREFIXES = new Set([
  'w', 'm', 'wp', 'a', 'pic', 'w14', 'w15', 'w16', 'w16cex', 'w16cid', 'w16se',
  'r', 'mc', 'v', 'o', 'w10', 'c', 'cx', 'dgm', 'wp14', 'xml'
]);

const ALLOWED_OOXML_NAMESPACES = new Set([
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  'http://schemas.microsoft.com/office/word/2006/wordml',
  'http://schemas.microsoft.com/office/word/2010/wordml',
  'http://schemas.microsoft.com/office/word/2012/wordml',
  'http://schemas.microsoft.com/office/word/2014/wordml',
  'http://schemas.microsoft.com/office/word/2016/wordml',
  'http://schemas.microsoft.com/office/word/2018/wordml',
  'http://schemas.microsoft.com/office/word/2020/wordml',
  'http://schemas.microsoft.com/office/word/2023/wordml',
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  'http://schemas.microsoft.com/office/2006/relationships',
  'http://schemas.openxmlformats.org/officeDocument/2006/math',
  'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
  'http://schemas.openxmlformats.org/drawingml/2006/main',
  'http://schemas.openxmlformats.org/drawingml/2006/picture',
  'http://schemas.openxmlformats.org/drawingml/2006/chart',
  'http://schemas.microsoft.com/office/drawing/2014/chartex',
  'http://schemas.openxmlformats.org/drawingml/2006/diagram',
  'http://schemas.openxmlformats.org/markup-compatibility/2006',
  'urn:schemas-microsoft-com:vml',
  'urn:schemas-microsoft-com:office:office',
  'urn:schemas-microsoft-com:office:word',
  'http://www.w3.org/2000/xmlns/',
  'http://www.w3.org/XML/1998/namespace'
]);

const DANGEROUS_TAGS = new Set([
  'script', 'iframe', 'embed', 'object', 'applet', 'form', 'input',
  'meta', 'link', 'style', 'html', 'body', 'head', 'base', 'textarea', 'button',
  'svg', 'img', 'video', 'audio', 'canvas'
]);

// Bare (unprefixed) attributes the engine itself emits on drawing anchors.
// wp:docPr/pic:cNvPr carry schema-level `id`/`name` with no prefix; every
// other formatting attribute the engine emits is namespace-prefixed
// (w:val, w:sz, w:color, ...) or is data-astra-id / xml:* / xmlns:*.
const ALLOWED_BARE_ATTRIBUTES = new Set(['id', 'name']);

function validateOxmlAttribute(el: Element, attr: Attr): void {
  const tagName = el.tagName || el.nodeName;
  const name: string = attr.name || '';
  const lower = name.toLowerCase();
  if (lower === 'data-astra-id') return;
  const colon = name.indexOf(':');
  const prefix = colon !== -1 ? name.slice(0, colon).toLowerCase() : '';
  const local = (colon !== -1 ? name.slice(colon + 1) : name).toLowerCase();
  if (local === 'style' || local.indexOf('on') === 0) {
    throw new InsertValidationError(
      `Disallowed attribute '${name}' on tag '<${tagName}>' in XML insert`,
      `Remove event-handler-style ('${name}') attributes; only OOXML formatting attributes (e.g. w:val, w:color, w:sz) and data-astra-id are permitted.`
    );
  }
  if (name === 'xmlns' || prefix === 'xmlns' || prefix === 'xml') return;
  if (colon !== -1 && ALLOWED_OOXML_PREFIXES.has(prefix)) return;
  const ans = (attr as Attr).namespaceURI;
  if (ans && ALLOWED_OOXML_NAMESPACES.has(ans)) return;
  if (colon === -1 && ALLOWED_BARE_ATTRIBUTES.has(lower)) return;
  throw new InsertValidationError(
    `Non-allowlisted attribute '${name}' on tag '<${tagName}>' in XML insert`,
    'Only OOXML namespace attributes (e.g. w:val, w:color, xml:space), data-astra-id, and drawing id/name are permitted.'
  );
}

function validateOxmlElement(el: Element): void {
  const tagName = el.tagName || el.nodeName;
  const lowerTag = tagName.toLowerCase();
  const localName = el.localName || (tagName.includes(':') ? tagName.split(':')[1] : tagName);
  const lowerLocal = localName.toLowerCase();

  if (DANGEROUS_TAGS.has(lowerTag) || DANGEROUS_TAGS.has(lowerLocal)) {
    throw new InsertValidationError(
      `Disallowed or dangerous tag '<${tagName}>' in XML insert`,
      'Only valid OOXML WordprocessingML elements (e.g. w:p, w:tbl, w:r) are permitted.'
    );
  }

  const prefix = el.prefix;
  const ns = el.namespaceURI;

  if (ns && !ALLOWED_OOXML_NAMESPACES.has(ns)) {
    throw new InsertValidationError(
      `Non-OOXML namespace '${ns}' on tag '<${tagName}>' in XML insert`,
      'Elements must belong to valid OOXML namespaces (e.g. w:*, m:*, wp:*, a:*, pic:*, w14:*, w15:*).'
    );
  }

  if (!ns && (!prefix || !ALLOWED_OOXML_PREFIXES.has(prefix))) {
    throw new InsertValidationError(
      `Non-OOXML tag '<${tagName}>' detected in XML insert`,
      'Elements must belong to valid OOXML namespaces (e.g. w:*, m:*, wp:*, a:*, pic:*, w14:*, w15:*).'
    );
  }

  const attrs = el.attributes;
  for (let i = 0; i < attrs.length; i++) {
    validateOxmlAttribute(el, attrs[i] as unknown as Attr);
  }
}

function validateAllOxmlElements(root: Element): void {
  validateOxmlElement(root);
  const descendants = root.getElementsByTagName('*');
  for (let i = 0; i < descendants.length; i++) {
    validateOxmlElement(descendants[i] as Element);
  }
}

// A table caption is a paragraph sibling whose pPr carries the Caption
// style (same marker operations/table.ts setCaption writes). Mirrored here
// so after-table inserts can land past a trailing caption sibling.
function isCaptionParagraph(n: Node | undefined): boolean {
  if (!n || n.type !== 'paragraph' || !n.xml) return false;
  const xml = n.xml as Element;
  if (typeof xml.getElementsByTagName !== 'function') return false;
  const pPr = xml.getElementsByTagName('w:pPr')[0] as Element | undefined;
  const pStyle = pPr?.getElementsByTagName('w:pStyle')[0] as Element | undefined;
  const v = pStyle?.getAttribute('w:val') ?? pStyle?.getAttribute('val');
  return v === 'Caption';
}

/**
 * After a section break: the break's sectPr becomes a copy of the section it
 * splits (page setup, columns, header/footer references, start settings), and
 * the requested break type moves to the following section, because w:type
 * says how its own section starts (ECMA-376 17.6.22). The following section
 * drops its header/footer references and title page, so it inherits them.
 */
function finishSectionBreak(breakP: Element, nextRevisionId: () => number): void {
  const newSectPr = breakP.getElementsByTagName('w:sectPr')[0];
  const governing = findGoverningSectPr(breakP);
  if (!newSectPr || !governing) return; // no later section: keep the minimal sectPr (not expected in a valid document)
  const breakVal = newSectPr.getElementsByTagName('w:type')[0]?.getAttribute('w:val') || 'nextPage';
  while (newSectPr.firstChild) newSectPr.removeChild(newSectPr.firstChild);
  for (const child of Array.from(governing.childNodes)) {
    if (child.nodeType === 1) newSectPr.appendChild(child.cloneNode(true));
  }
  // A pending change of the section properties (w:sectPrChange from a tracked page setup) is copied with them: both
  // sections had the old properties. Each copy is a revision of its own and takes a new id; two revisions with one id
  // make the file invalid.
  const revisionNames = new Set<string>(REVISION_TAGS);
  for (const el of Array.from(newSectPr.getElementsByTagName('*'))) {
    if (revisionNames.has(el.localName) && el.getAttribute('w:id') !== null) el.setAttribute('w:id', String(nextRevisionId()));
  }
  upsertSectPrChild(governing, 'w:type').setAttribute('w:val', breakVal);
  for (const child of Array.from(governing.childNodes)) {
    const tag = child.nodeType === 1 ? (child as Element).tagName : '';
    if (tag === 'w:titlePg' || tag === 'w:headerReference' || tag === 'w:footerReference') {
      governing.removeChild(child);
    }
  }
  for (const child of Array.from(governing.childNodes)) {
    if (child.nodeType === 1 && (child as Element).tagName === 'w:pgNumType') {
      (child as Element).removeAttribute('w:start');
    }
  }
}

/** First w:sectPr after `from` in document order: paragraph-level in a later block, else body-level. */
function findGoverningSectPr(from: Element): Element | null {
  let sib: ChildNode | null = from.nextSibling;
  while (sib) {
    if (sib.nodeType === 1) {
      const el = sib as Element;
      if (el.tagName === 'w:sectPr') return el;
      if (el.tagName === 'w:p') {
        const hit = el.getElementsByTagName('w:sectPr')[0];
        if (hit) return hit;
      }
    }
    sib = sib.nextSibling;
  }
  return null;
}

interface ResolvedCellPadding {
  top?: number;
  bottom?: number;
  left?: number;
  right?: number;
}

function validateTableCellPadding(val: unknown): ResolvedCellPadding {
  if (typeof val === 'number') {
    if (!Number.isInteger(val) || val < 0) {
      throw toError(
        'E_VALIDATION',
        `Invalid table cellPadding: expected non-negative integer dxa, got ${val}.`,
        'pass cellPadding as a non-negative integer (e.g. 120) or an object specifying sides { top, bottom, left, right }'
      );
    }
    return { top: val, bottom: val, left: val, right: val };
  }
  if (typeof val === 'object' && val !== null && !Array.isArray(val)) {
    const obj = val as Record<string, unknown>;
    const allowedSides = new Set(['top', 'bottom', 'left', 'right']);
    const keys = Object.keys(obj);
    for (const key of keys) {
      if (!allowedSides.has(key)) {
        throw toError(
          'E_VALIDATION',
          `Invalid table cellPadding: unknown side '${key}'.`,
          'use only valid sides: top, bottom, left, right with non-negative integer values'
        );
      }
    }
    const sides = ['top', 'bottom', 'left', 'right'] as const;
    let foundSide = false;
    const resolved: ResolvedCellPadding = {};
    for (const side of sides) {
      const sideVal = obj[side];
      if (sideVal !== undefined) {
        if (typeof sideVal !== 'number' || !Number.isInteger(sideVal) || sideVal < 0) {
          throw toError(
            'E_VALIDATION',
            `Invalid table cellPadding.${side}: expected non-negative integer dxa, got ${typeof sideVal === 'number' ? sideVal : JSON.stringify(sideVal)}.`,
            `pass ${side} as a non-negative integer (e.g. 120)`
          );
        }
        resolved[side] = sideVal;
        foundSide = true;
      }
    }
    if (!foundSide) {
      throw toError(
        'E_VALIDATION',
        'Invalid table cellPadding: object must contain at least one valid side (top, bottom, left, right).',
        'specify at least one side with a non-negative integer value, e.g. { top: 120, bottom: 120, left: 160, right: 160 }'
      );
    }
    return resolved;
  }
  throw toError(
    'E_VALIDATION',
    `Invalid table cellPadding: expected non-negative integer or object, got ${typeof val === 'string' ? `"${val}"` : JSON.stringify(val)}.`,
    'pass cellPadding as a non-negative integer (e.g. 120) or an object specifying sides { top, bottom, left, right }'
  );
}

/**
 * A set of the paragraph ids that a document already uses. The engine shares one between insert operations in a batch so that the document is scanned once.
 */
export interface ParaIdScanCache {
  set: Set<string> | null;
}

function scanUsedParaIds(doc: Document): Set<string> {
  const used = new Set<string>();
  const allParas = doc.getElementsByTagName('w:p');
  const count = allParas.length;
  for (let i = 0; i < count; i++) {
    const v = (allParas[i] as unknown as Element).getAttribute?.('w14:paraId');
    if (v && isValidParaId(v)) used.add(v.toUpperCase());
  }
  return used;
}

interface CellRunSegment {
  text: string;
  /** `text` is the LaTeX of an inline formula. */
  math?: boolean;
  bold?: boolean;
  italic?: boolean;
  strike?: boolean;
  code?: boolean;
  linkUrl?: string;
  underline?: boolean;
  vertAlign?: 'subscript' | 'superscript';
}

/** What the tags that are open say about the look of the text. */
function tagLook(open: ReadonlySet<'sub' | 'sup' | 'u'>): { underline?: boolean; vertAlign?: 'subscript' | 'superscript' } {
  return {
    ...(open.has('u') ? { underline: true } : {}),
    ...(open.has('sup') ? { vertAlign: 'superscript' as const } : open.has('sub') ? { vertAlign: 'subscript' as const } : {}),
  };
}

function extractCellInlineSegments(
  tokens: readonly any[],
  flags: { bold?: boolean; italic?: boolean; strike?: boolean; code?: boolean; linkUrl?: string } = {},
  open: Set<'sub' | 'sup' | 'u'> = new Set()
): CellRunSegment[] {
  const segments: CellRunSegment[] = [];
  for (const token of tokens) {
    switch (token.type) {
      case 'text':
      case 'escape': {
        const text = unescapeMarkedText(token.text ?? token.raw ?? '');
        if (text.length > 0) {
          segments.push({ text, ...flags, ...tagLook(open) });
        }
        break;
      }
      case 'strong':
        segments.push(...extractCellInlineSegments(token.tokens ?? [], { ...flags, bold: true }, open));
        break;
      case 'em':
        segments.push(...extractCellInlineSegments(token.tokens ?? [], { ...flags, italic: true }, open));
        break;
      case 'del':
        segments.push(...extractCellInlineSegments(token.tokens ?? [], { ...flags, strike: true }, open));
        break;
      case 'codespan': {
        const text = unescapeMarkedText(token.text ?? token.raw ?? '');
        if (text.length > 0) {
          segments.push({ text, ...flags, ...tagLook(open), code: true });
        }
        break;
      }
      case 'link': {
        const href = String(token.href ?? '');
        segments.push(...extractCellInlineSegments(token.tokens ?? [], { ...flags, linkUrl: href }, open));
        break;
      }
      case 'parenMath': {
        if (flags.linkUrl !== undefined) {
          throw new Error('E_VALIDATION: inline math inside a link is out of scope. Remedy: move the math outside the link text.');
        }
        segments.push({ text: String(token.text ?? ''), ...flags, math: true });
        break;
      }
      case 'br':
        segments.push({ text: ' ', ...flags });
        break;
      case 'html': {
        const tag = inlineTag(String(token.raw ?? ''));
        // A tag that is not one of the four stays as the text that was typed.
        if (!tag) segments.push({ text: String(token.raw ?? ''), ...flags });
        else if (tag.name === 'br') segments.push({ text: '\n', ...flags });
        else if (tag.closing) open.delete(tag.name);
        else open.add(tag.name);
        break;
      }
      default: {
        if (Array.isArray(token.tokens) && token.tokens.length > 0) {
          segments.push(...extractCellInlineSegments(token.tokens, flags, open));
        } else if (typeof token.text === 'string' && token.text.length > 0) {
          segments.push({ text: unescapeMarkedText(token.text), ...flags, ...tagLook(open) });
        } else if (typeof token.raw === 'string' && token.raw.length > 0) {
          segments.push({ text: token.raw, ...flags });
        }
        break;
      }
    }
  }
  return segments;
}

/**
 * The text of a cell as `insert table` reads it: whether it has marks or a formula that runs of their own must show, and its words with
 * escapes read and marks left out.
 */
export function readCellMarks(text: string): { marked: boolean; text: string } {
  const math = text.includes('\\(');
  if (!math && !/[*_`~[]|<(?:br|\/?(?:sub|sup|u))[\s/>]/i.test(text)) return { marked: false, text };
  const segments = extractCellInlineSegments(math ? lexInlineMarkdown(text) : marked.Lexer.lexInline(text));
  const shown = segments.some((s) => s.math || s.bold || s.italic || s.strike || s.code || s.underline || s.vertAlign || s.linkUrl !== undefined);
  return { marked: shown, text: segments.map((s) => s.text).join('') };
}

function appendTagLook(doc: Document, rPr: Element, seg: { underline?: boolean; vertAlign?: string }): void {
  const add = (tag: string, val: string): void => {
    const el = createWordElement(doc, tag);
    el.setAttribute('w:val', val);
    rPr.appendChild(el);
  };
  if (seg.underline) add('w:u', 'single');
  if (seg.vertAlign) add('w:vertAlign', seg.vertAlign);
}

/**
 * Writes inline Markdown (bold, italic, strike, code, links and the four tags) as runs of a paragraph, as table cells and composed notes read it.
 * `markdown` says that the text is Markdown, so that a backslash escape or an entity is read even when there is no other mark. `addLink` gives the
 * relationship of a link in a part other than the document.
 */
export function appendMarkdownRuns(
  doc: Document,
  p: Element,
  cellText: string,
  options: { defaultBold?: boolean; ast?: DocumentAST; parser?: DocxParser; guide?: StyleGuideConfig; markdown?: boolean; math?: boolean; addLink?: (url: string) => string }
): void {
  const { defaultBold = false, ast, parser, guide } = options;
  if (cellText.length === 0) {
    const r = createWordElement(doc, 'w:r');
    if (defaultBold) {
      const rPr = createWordElement(doc, 'w:rPr');
      rPr.appendChild(createWordElement(doc, 'w:b'));
      r.appendChild(rPr);
    }
    r.appendChild(createTextElement(doc, ''));
    p.appendChild(r);
    return;
  }

  // Fast path for cells with zero markdown syntax markers
  const math = options.math === true && cellText.includes('\\(');
  if (!options.markdown && !math && !/[*_`~[]|<(?:br|\/?(?:sub|sup|u))[\s/>]/i.test(cellText)) {
    const r = createWordElement(doc, 'w:r');
    if (defaultBold) {
      const rPr = createWordElement(doc, 'w:rPr');
      rPr.appendChild(createWordElement(doc, 'w:b'));
      r.appendChild(rPr);
    }
    appendRunText(r, cellText);
    p.appendChild(r);
    return;
  }

  const tokens = math ? lexInlineMarkdown(cellText) : marked.Lexer.lexInline(cellText);
  const segments = extractCellInlineSegments(tokens);

  if (segments.length === 0) {
    const r = createWordElement(doc, 'w:r');
    if (defaultBold) {
      const rPr = createWordElement(doc, 'w:rPr');
      rPr.appendChild(createWordElement(doc, 'w:b'));
      r.appendChild(rPr);
    }
    appendRunText(r, cellText);
    p.appendChild(r);
    return;
  }

  let i = 0;
  while (i < segments.length) {
    const seg = segments[i];
    if (seg.math) {
      assertSafeLatex(seg.text);
      p.appendChild(latexToOmmlElement(doc, seg.text));
      i++;
    } else if (!seg.linkUrl) {
      const r = createWordElement(doc, 'w:r');
      const isBold = defaultBold || !!seg.bold;
      const needsRPr = isBold || seg.italic || seg.strike || seg.code || seg.underline || seg.vertAlign;
      if (needsRPr) {
        const rPr = createWordElement(doc, 'w:rPr');
        if (isBold) rPr.appendChild(createWordElement(doc, 'w:b'));
        if (seg.italic) rPr.appendChild(createWordElement(doc, 'w:i'));
        if (seg.strike) rPr.appendChild(createWordElement(doc, 'w:strike'));
        appendTagLook(doc, rPr, seg);
        if (seg.code) {
          const rFonts = createWordElement(doc, 'w:rFonts');
          rFonts.setAttribute('w:ascii', inlineCodeFont(guide));
          rFonts.setAttribute('w:hAnsi', inlineCodeFont(guide));
          rPr.appendChild(rFonts);
        }
        sortChildrenBySchema(rPr, RPR_CHILD_ORDER);
        r.appendChild(rPr);
      }
      appendRunText(r, seg.text);
      p.appendChild(r);
      i++;
    } else {
      const targetUrl = seg.linkUrl;
      const relDecision = auditExternalRelTarget(targetUrl);
      if (!relDecision.allowed) {
        throw new Error(
          `E_VALIDATION: link scheme '${relDecision.scheme}' is not allowed. Remedy: use http, https, mailto, ftp, tel, sms, or a relative address.`
        );
      }

      let relId = '';
      if (options.addLink) {
        relId = options.addLink(targetUrl);
      } else if (ast) {
        relId = allocateSafeHyperlinkRId(ast);
        ast.relationships[relId] = {
          type: HYPERLINK_REL_TYPE,
          target: targetUrl,
          targetMode: 'External',
        };
        if (parser) {
          const zipAdapter = parser.getZipAdapter();
          const relsPath = 'word/_rels/document.xml.rels';
          if (zipAdapter.hasFile(relsPath)) {
            const relsRaw = zipAdapter.readText(relsPath);
            assertNoXxe(relsRaw, relsPath);
            const relsDoc = new DOMParser().parseFromString(relsRaw, 'text/xml');
            const relsEl = relationshipsRoot(relsDoc);
            if (relsEl) {
              const rel = createRelationshipElement(relsDoc);
              rel.setAttribute('Id', relId);
              rel.setAttribute('Type', HYPERLINK_REL_TYPE);
              rel.setAttribute('Target', targetUrl);
              rel.setAttribute('TargetMode', 'External');
              relsEl.appendChild(rel);
              zipAdapter.writeText(relsPath, new XMLSerializer().serializeToString(relsDoc));
            }
          }
        }
      }

      const linkEl = createWordElement(doc, 'w:hyperlink');
      if (relId) linkEl.setAttribute('r:id', relId);
      linkEl.setAttribute('w:history', '1');

      while (i < segments.length && segments[i].linkUrl === targetUrl) {
        const lSeg = segments[i];
        const r = createWordElement(doc, 'w:r');
        const isBold = defaultBold || !!lSeg.bold;
        const rPr = createWordElement(doc, 'w:rPr');
        if (isBold) rPr.appendChild(createWordElement(doc, 'w:b'));
        if (lSeg.italic) rPr.appendChild(createWordElement(doc, 'w:i'));
        if (lSeg.strike) rPr.appendChild(createWordElement(doc, 'w:strike'));
        if (lSeg.vertAlign) appendTagLook(doc, rPr, { vertAlign: lSeg.vertAlign });
        if (lSeg.code) {
          const rFonts = createWordElement(doc, 'w:rFonts');
          rFonts.setAttribute('w:ascii', inlineCodeFont(guide));
          rFonts.setAttribute('w:hAnsi', inlineCodeFont(guide));
          rPr.appendChild(rFonts);
        }
        const color = createWordElement(doc, 'w:color');
        color.setAttribute('w:val', linkColourOf(parser));
        rPr.appendChild(color);
        const underline = createWordElement(doc, 'w:u');
        underline.setAttribute('w:val', linkUnderlineOf(parser));
        rPr.appendChild(underline);

        sortChildrenBySchema(rPr, RPR_CHILD_ORDER);
        r.appendChild(rPr);
        appendRunText(r, lSeg.text);
        linkEl.appendChild(r);
        i++;
      }
      p.appendChild(linkEl);
    }
  }
  if (math) anchorLoneFormula(p);
}

/** Light grey used for table borders when no style guide colour applies (Word draws `auto` black). */
export const DEFAULT_TABLE_BORDER_COLOR = 'BFBFBF';

/** Guide `tables.borderColor` as 6-char uppercase hex; any other value falls back to the light grey default. */
export function resolveTableBorderColor(guide?: StyleGuideConfig): string {
  const raw = guide?.tables?.borderColor;
  if (typeof raw === 'string') {
    const hex = raw.replace(/^#/, '').toUpperCase();
    if (/^[0-9A-F]{6}$/.test(hex)) return hex;
  }
  return DEFAULT_TABLE_BORDER_COLOR;
}
/** Gives every run below `el` that has no size of its own the size `size` (half points). */
function setTextSize(doc: Document, el: Element, size: number): void {
  for (const run of Array.from(el.getElementsByTagName('w:r'))) {
    let rPr = Array.from(run.childNodes).find((child) => (child as Element).tagName === 'w:rPr') as Element | undefined;
    if (!rPr) {
      rPr = createWordElement(doc, 'w:rPr');
      run.insertBefore(rPr, run.firstChild);
    }
    if (rPr.getElementsByTagName('w:sz').length > 0) continue;
    for (const name of ['w:sz', 'w:szCs']) {
      const at = createWordElement(doc, name);
      at.setAttribute('w:val', String(size));
      rPr.appendChild(at);
    }
    sortChildrenBySchema(rPr, RPR_CHILD_ORDER);
  }
}

/** Keys of the style operation that an insert does not read. */
const FORMATTING_KEYS: ReadonlySet<string> = new Set(['bold', 'italic', 'underline', 'strikethrough', 'fontFamily', 'fontSize', 'color', 'highlight', 'alignment', 'lineSpacing', 'lineRule', 'indentLeft', 'indentRight', 'indentFirstLine', 'indentHanging']);

/** The size of the text of a table cell, in half points: of the default paragraph style, of the table style, or of the document. */
function tableTextSize(parser: DocxParser | undefined, tableStyleId: string): number {
  const styles = parser?.getStyleElements();
  if (!styles) return 21;
  const sizeOf = (el: Element | undefined): number | undefined => {
    // The run properties of the style itself, not those of its parts for banded rows and the like.
    const holder = el?.tagName === 'w:docDefaults' ? el.getElementsByTagName('w:rPrDefault')[0] : el;
    const rPr = holder && Array.from(holder.childNodes).find((child) => (child as Element).tagName === 'w:rPr') as Element | undefined;
    const value = Number(rPr?.getElementsByTagName('w:sz')[0]?.getAttribute('w:val'));
    return value > 0 ? value : undefined;
  };
  const inherited = (id: string): number | undefined => {
    const seen = new Set<string>();
    for (let at: string | null | undefined = id; at && !seen.has(at); at = styles.get(at)?.getElementsByTagName('w:basedOn')[0]?.getAttribute('w:val')) {
      seen.add(at);
      const size = sizeOf(styles.get(at));
      if (size !== undefined) return size;
    }
    return undefined;
  };
  return inherited('Normal') ?? inherited(tableStyleId) ?? sizeOf(styles.get('docDefaults')) ?? 20;
}

export function executeInsert(op: InsertOperation, ast: DocumentAST, parser?: DocxParser, guide?: StyleGuideConfig, paraIdCache?: ParaIdScanCache): { revisionIds?: number[]; warnings?: string[] } | void {
  let anchorSection: Section | null = null;
  let anchorIndex = -1;
  let anchorNode: Node | undefined;

  // Destination store resolves first: bad targets fail closed before any
  // lookup or mutation. Accepts flat or params-nested values so the strict
  // schema gate (which allowlists params content) can carry them.
  const hfParams = (op.params ?? {}) as Record<string, unknown>;
  // Nested params win on conflict (params is the deliberate channel);
  // mirrors the field pick pattern.
  const hfPick = (key: string): unknown =>
    hfParams[key] !== undefined ? hfParams[key] : op[key];
  // insertType is op-derived only, so hoisting it here (ahead of anchor
  // resolution) changes nothing for the body path.
  const insertType = ((op.type as string) === 'insert' || !op.type)
    ? (op.insertType || op.paragraphType || op.nodeType || (op.headers || op.rows ? 'table' : op.xml ? 'xml' : 'paragraph'))
    : (op.type || 'paragraph');
  const hfTarget = resolveHeaderFooterTarget('insert', hfPick('target'), hfPick('pageType'), hfPick('sectionIndex'), parser);
  const toHeaderFooter = hfTarget.target === 'header' || hfTarget.target === 'footer';
  // Only paragraph-rooted content (paragraph, divider, horizontalRule all
  // build w:p roots) can append to a header/footer part. Tables, raw XML,
  // and breaks fail closed with a working alternative instead of landing
  // half-supported markup in a repeating part.
  if (toHeaderFooter) {
    if (insertType !== 'paragraph' && insertType !== 'divider' && insertType !== 'horizontalRule') {
      throw new Error(
        `E_VALIDATION: insert type '${String(insertType)}' cannot target '${hfTarget.target}' (a header or footer takes a paragraph, divider, horizontalRule, table or image). ` +
          `Remedy: omit target (or pass target:'body') for '${String(insertType)}', or use { action:'headerFooter', operation:'set', targetType:'${hfTarget.target}', xmlContent:'...' } for full-part content.`
      );
    }
    if (!parser) {
      throw new Error(
        `E_VALIDATION: insert to ${hfTarget.target} needs a parser-attached session (parts live in the document package). ` +
          `Remedy: run against an opened document (open_document first) instead of a headless AST, or use target:'body'.`
      );
    }
  }

  if (!toHeaderFooter) {
    for (const section of ast.sections) {
      anchorIndex = section.nodes.findIndex(n => n.id === op.anchor);
      if (anchorIndex !== -1) {
        anchorSection = section;
        anchorNode = section.nodes[anchorIndex];
        break;
      }
    }

    // Fallback: only a missing/'default' anchor may resolve to the last node;
    // an explicit but unknown/stale anchor must fail loudly so callers self-correct.
    // The end of the document is the last block of the last section that has one.
    if (!anchorNode && (!op.anchor || op.anchor === 'default')) {
      const lastWithBlocks = [...ast.sections].reverse().find((section) => section.nodes.length > 0);
      if (lastWithBlocks) {
        anchorSection = lastWithBlocks;
        anchorIndex = anchorSection.nodes.length - 1;
        anchorNode = anchorSection.nodes[anchorIndex];
        op.position = 'after';
      }
    }
  }

  if (!anchorNode && !toHeaderFooter) {
    throw new Error(
      `Anchor node '${op.anchor}' not found in document. ` +
      `Re-read the current structure with inspect_document and retry with a valid node id.`
    );
  }

  // Body-path guarantee for the branches below: the throw above leaves
  // anchorNode defined whenever !toHeaderFooter, so this alias is the
  // defined node on every body path (header/footer paths never read it).
  const bodyAnchorNode = anchorNode as Node;
  // Same guarantee for the section: anchorSection is assigned everywhere
  // anchorNode is, so it is defined on every body path below.
  const bodyAnchorSection = anchorSection as Section;

  if (anchorNode) {
    validateVersion(anchorNode, op.expectedVersion);
  }

  // Header/footer inserts ignore anchor/position (append in call order);
  // their owner document is the live package DOM.
  const doc = anchorNode ? anchorNode.xml.ownerDocument : parser!.getDocumentDom();
  if (!doc) throw new Error("Document not found on anchor node");

  const astNodeIds = idsInUse(ast);

  // Create new XML
  const newId = op.id || mintInsertId(deriveInsertSeed(op), astNodeIds, '_bk_new'); // Generate unique ID or use provided
  if (op.id) parser?.claimId(op.id);
  // insertType was hoisted above anchor resolution (op-derived only).

  // Explicit per-op revision flag only: the document-level tracking setting
  // does not alter inserts (a fresh paragraph has no baseline to diff, so
  // silent creation stays the default unless the caller opts in here).
  // Non-boolean values fail closed before any mutation; true on anything
  // but a paragraph insert fails closed (no other type emits w:ins).
  const rawTrack = op.trackChanges;
  if (rawTrack !== undefined && rawTrack !== true && rawTrack !== false) {
    throw new Error(
      `E_VALIDATION: insert trackChanges must be a boolean (got '${String(rawTrack)}'). ` +
        `Remedy: pass trackChanges:true to wrap the inserted runs in w:ins, or omit it for a silent insert.`
    );
  }
  const trackOn = trackingRequested(op, ast.settings.trackChanges);

  interface CreatedElementInfo {
    xml: Element;
    id: string;
    type: 'paragraph' | 'table';
  }
  const createdElements: CreatedElementInfo[] = [];
  const warnings: string[] = [];

  // True when the paragraph path wrapped its runs in w:ins (drives the
  // metadata flag below so it never claims markup that is not in the XML).
  let trackedWrapped = false;
  const trackedIds: number[] = [];

  // Code-bookmark id minted by the paragraph path for fenced code (null for
  // every other insert type); drives the hasBookmark metadata flag below.
  let codeBookmarkId: string | null = null;
  /** The paragraph style that `params.style` gave the new paragraph; the live node reports it as a loaded document would. */
  let insertedStyleId: string | undefined;

  const characterStyle = (op.characterStyle ?? (op.params as Record<string, unknown> | undefined)?.characterStyle) as unknown;
  if (placeholderOf(op) && insertType !== 'paragraph') {
    throw new InsertValidationError(`placeholder marks the words of a paragraph, not an insert of type '${insertType}'`, "Use type 'paragraph', or style with placeholder on the block afterwards.");
  }
  // Formatting written inside `params` was dropped without a word, so the text came out unformatted.
  const unread = Object.keys(op.params ?? {}).filter((key) => FORMATTING_KEYS.has(key));
  if (unread.length > 0) {
    throw new InsertValidationError(`insert does not format the text: params.${unread.join(', params.')} would be ignored`, "Give the insert an \"id\" and add a style operation on it: {\"action\":\"style\",\"target\":\"<id>\",\"bold\":true}.");
  }
  // The look of a drawn line was dropped without a word on every other insert.
  const lineOnly = insertType === 'divider' || insertType === 'horizontalRule' || insertType === 'image' || insertType === 'chart'
    ? [] : (['color', 'thickness', 'lineStyle', 'spacingBefore', 'spacingAfter'] as const).filter((key) => (op as unknown as Record<string, unknown>)[key] !== undefined);
  if (lineOnly.length > 0) {
    throw new InsertValidationError(`insert of type '${insertType}' does not read ${lineOnly.join(', ')}: these set the look of a divider`, "Give the insert an \"id\" and add a style operation on it: {\"action\":\"style\",\"target\":\"<id>\",\"color\":\"FF0000\",\"spacingBefore\":240}.");
  }
  const { columns, spacing } = op;
  if ((columns !== undefined || spacing !== undefined) && insertType !== 'sectionBreak') {
    throw new InsertValidationError(`insert of type '${insertType}' has no columns`, "Use type 'sectionBreak' with columns for the section that follows, or action 'section' operation 'setColumns' for a section that exists.");
  }
  if (spacing !== undefined && columns === undefined) {
    throw new InsertValidationError('spacing is the space between columns, and no columns are given', 'Pass columns with it, such as columns: 2.');
  }
  if (op.style !== undefined && insertType !== 'paragraph') {
    throw new InsertValidationError(`style is the paragraph style of an insert of type 'paragraph', not of '${insertType}'`, "For a table pass tableStyle; for a line pass lineStyle.");
  }
  if (characterStyle !== undefined && insertType !== 'paragraph') {
    throw new InsertValidationError(`characterStyle goes on the text of a paragraph, not on an insert of type '${insertType}'`, "Use type 'paragraph', or namedStyle apply on the block afterwards.");
  }
  let characterStyleId: string | undefined;
  if (characterStyle !== undefined) {
    characterStyleId = requireCharacterStyle(parser, String(characterStyle));
  }

  if (insertType === 'paragraph') {
    const newNodeXml = createWordElement(doc, 'w:p');
    newNodeXml.setAttribute('data-astra-id', newId);
    // Code blocks (fenced code via compose, or explicit params.codeBlock):
    // text runs carry the template Code character style (the guide's code
    // font, body text colour, 10pt) with direct formatting mirroring it, and the paragraph gets
    // block shading, a box border, and an indent. A fenced language rides in
    // a bookmark (_AstraCode_<lang>) so exporters rebuild the fence with its
    // tag instead of silently dropping it.
    const codeBag = (op.params ?? {}) as Record<string, unknown>;
    const codeLangRaw = codeBag.codeLanguage;
    const isCodeBlock = codeBag.codeBlock === true || typeof codeLangRaw === 'string';
    const codeLang = typeof codeLangRaw === 'string'
      ? codeLangRaw.replace(/[^A-Za-z0-9_]/g, '').slice(0, 24)
      : '';
    if (isCodeBlock) {
      const pPr = createWordElement(doc, 'w:pPr');
      const shd = createWordElement(doc, 'w:shd');
      shd.setAttribute('w:val', 'clear');
      shd.setAttribute('w:color', 'auto');
      // Guide skin (explicit op colors do not exist on this path — the guide
      // fills the omitted values, else the legacy grays stay byte-identical).
      shd.setAttribute('w:fill', (guide?.codeBlocks?.background ?? 'F2F2F2').replace(/^#/, '').toUpperCase());
      pPr.appendChild(shd);
      const pBdr = createWordElement(doc, 'w:pBdr');
      for (const side of ['top', 'left', 'bottom', 'right']) {
        const edge = createWordElement(doc, `w:${side}`);
        edge.setAttribute('w:val', 'single');
        edge.setAttribute('w:sz', '6');
        edge.setAttribute('w:space', '4');
        edge.setAttribute('w:color', (guide?.codeBlocks?.borderColor ?? 'D1D5DB').replace(/^#/, '').toUpperCase());
        pBdr.appendChild(edge);
      }
      pPr.appendChild(pBdr);
      const spacing = createWordElement(doc, 'w:spacing');
      spacing.setAttribute('w:before', '120');
      spacing.setAttribute('w:after', '120');
      pPr.appendChild(spacing);
      // Word draws a paragraph border outside the indent, by the border's `w:space` (4 pt = 80 twips). An
      // indent of that size on both sides puts the box on the text margins; a left indent alone (180) pushed
      // the box 5 pt right of the margin and let it hang 4 pt past the right margin.
      const ind = createWordElement(doc, 'w:ind');
      ind.setAttribute('w:left', '80');
      ind.setAttribute('w:right', '80');
      pPr.appendChild(ind);
      sortChildrenBySchema(pPr, PPR_CHILD_ORDER);
      newNodeXml.appendChild(pPr);
    }
    // A paragraph style for the new paragraph (a heading is a paragraph with a heading style). The style is part of
    // the insertion, so a tracked insert needs no separate formatting change and Reject All removes the paragraph whole.
    const styleParam = codeBag.style ?? op.style;
    if (styleParam !== undefined) {
      if (typeof styleParam !== 'string' || !styleParam.trim()) {
        throw new Error(`E_VALIDATION: insert style (or params.style) must be a style name or id such as 'Heading 1' (got ${JSON.stringify(styleParam)}). Remedy: pass a non-empty string or omit it.`);
      }
      const styleId = requireParagraphStyle(parser, styleParam);
      let pPr = newNodeXml.getElementsByTagName('w:pPr')[0] as Element | undefined;
      if (!pPr) {
        pPr = createWordElement(doc, 'w:pPr');
        newNodeXml.insertBefore(pPr, newNodeXml.firstChild);
      }
      const pStyle = createWordElement(doc, 'w:pStyle');
      pStyle.setAttribute('w:val', styleId);
      appendInSchemaOrder(pPr, pStyle, PPR_CHILD_ORDER);
      insertedStyleId = styleId;
    }
    if (isCodeBlock && codeLang) {
      // Canonical allocator (scan + process-wide high-water reservation):
      // every code bookmark id is unique even for pre-insert batching.
      codeBookmarkId = String(allocateNextBookmarkId(doc as unknown as Document));
      const bmStart = createWordElement(doc, 'w:bookmarkStart');
      bmStart.setAttribute('w:id', codeBookmarkId);
      bmStart.setAttribute('w:name', `_AstraCode_${codeLang}`);
      newNodeXml.appendChild(bmStart);
    }
    const marks = op.markdown === true && !isCodeBlock;
    if (op.text && marks) {
      // A link is related from the part that holds it, and only the body has a way to add the relationship here.
      if (toHeaderFooter && /\]\(/.test(op.text)) {
        throw toError('E_VALIDATION', 'insert: marked text with a link cannot go into a header or footer', "leave out the link, or put it there with action 'hyperlink' after the insert.");
      }
      appendMarkdownRuns(doc, newNodeXml, op.text, { markdown: true, math: true, ast, parser, guide });
    } else if (op.text) {
      // Embedded newlines become break-separated runs (one w:r per line,
      // w:br between lines) so multi-line text keeps its line breaks in
      // Word and in the exporters instead of collapsing into one w:t.
      const lines = op.text.split(/\r\n|\r|\n/);
      const contentRuns: Element[] = [];
      for (let li = 0; li < lines.length; li++) {
        if (li > 0) {
          const brRun = createWordElement(doc, 'w:r');
          brRun.appendChild(createWordElement(doc, 'w:br'));
          contentRuns.push(brRun);
        }
        if (lines[li].length > 0) {
          const run = createWordElement(doc, 'w:r');
          if (isCodeBlock) {
            const rPr = createWordElement(doc, 'w:rPr');
            const rStyle = createWordElement(doc, 'w:rStyle');
            rStyle.setAttribute('w:val', 'Code');
            rPr.appendChild(rStyle);
            const rFonts = createWordElement(doc, 'w:rFonts');
            rFonts.setAttribute('w:ascii', blockCodeFont(guide));
            rFonts.setAttribute('w:hAnsi', blockCodeFont(guide));
            rPr.appendChild(rFonts);
            const sz = createWordElement(doc, 'w:sz');
            sz.setAttribute('w:val', '20');
            rPr.appendChild(sz);
            const szCs = createWordElement(doc, 'w:szCs');
            szCs.setAttribute('w:val', '20');
            rPr.appendChild(szCs);
            sortChildrenBySchema(rPr, RPR_CHILD_ORDER);
            run.appendChild(rPr);
          }
          appendRunText(run, lines[li]);
          contentRuns.push(run);
        }
      }
      for (const r of contentRuns) newNodeXml.appendChild(r);
    }
    if (codeBookmarkId !== null) {
      const bmEnd = createWordElement(doc, 'w:bookmarkEnd');
      bmEnd.setAttribute('w:id', codeBookmarkId);
      newNodeXml.appendChild(bmEnd);
    }
    // A task item of a Markdown list: a check box before the text.
    const checkbox = (op.params as Record<string, unknown> | undefined)?.checkbox;
    if (checkbox !== undefined) {
      if (typeof checkbox !== 'boolean') throw toError('E_VALIDATION', `insert params.checkbox must be true or false (got ${String(checkbox)})`, 'pass true for a ticked box, false for an empty one.');
      prependCheckbox(newNodeXml, checkbox);
    }
    // Put on before a tracked insert wraps the runs, so it is part of the insertion and not a formatting change of its own.
    if (characterStyleId !== undefined) applyCharacterStyle(newNodeXml, newId, characterStyleId, {}, () => takeRevisionId(ast));
    const mark = placeholderOf(op);
    if (mark) markPlaceholder(newNodeXml, newId, mark, {}, () => takeRevisionId(ast));
    createdElements.push({ xml: newNodeXml, id: newId, type: 'paragraph' });
  } else if (insertType === 'pageBreak') {
    const newNodeXml = createWordElement(doc, 'w:p');
    newNodeXml.setAttribute('data-astra-id', newId);
    const run = createWordElement(doc, 'w:r');
    const br = createWordElement(doc, 'w:br');
    const breakType = op.breakType ?? op.params?.breakType;
    if (breakType !== undefined && breakType !== 'nextPage' && breakType !== 'nextColumn') {
      throw toError('E_VALIDATION', `a page break has no breakType '${String(breakType)}'`, "omit breakType for a page break, or pass breakType:'nextColumn' for a column break.");
    }
    br.setAttribute('w:type', breakType === 'nextColumn' ? 'column' : 'page');
    run.appendChild(br);
    newNodeXml.appendChild(run);
    createdElements.push({ xml: newNodeXml, id: newId, type: 'paragraph' });
  } else if (insertType === 'sectionBreak') {
    // B-2: a section break is a paragraph whose pPr carries the w:sectPr
    // delimiter (ECMA-376 §17.6.18: w:type inside sectPr selects the break).
    // Minimal sectPr (type only); finishSectionBreak completes the sectPr after placement.
    // Shape note: the strict insertOp schema carries top-level breakType only
    // (no params key — params would be rejected at the schema gate); the
    // params.breakType fallback below is honored for direct-engine calls only.
    const VALID_BREAK_TYPES = new Set(['nextPage', 'nextColumn', 'continuous', 'evenPage', 'oddPage']);
    const rawBreak = op.breakType ?? op.params?.breakType;
    const breakVal = String(rawBreak ?? 'nextPage');
    if (!VALID_BREAK_TYPES.has(breakVal)) {
      throw new Error(
        `E_VALIDATION: invalid breakType '${breakVal}'. ` +
          `Allowed: nextPage|nextColumn|continuous|evenPage|oddPage (ST_SectionMark). ` +
          `Remedy: pass { action:'insert', type:'sectionBreak', anchor, position, breakType:'nextPage' } with one of the allowed values.`
      );
    }
    const newNodeXml = createWordElement(doc, 'w:p');
    newNodeXml.setAttribute('data-astra-id', newId);
    const pPr = createWordElement(doc, 'w:pPr');
    const sectPr = createWordElement(doc, 'w:sectPr');
    const typeEl = createWordElement(doc, 'w:type');
    typeEl.setAttribute('w:val', breakVal);
    sectPr.appendChild(typeEl);
    pPr.appendChild(sectPr);
    newNodeXml.appendChild(pPr);
    createdElements.push({ xml: newNodeXml, id: newId, type: 'paragraph' });
  } else if (insertType === 'divider' || insertType === 'horizontalRule') {
    const newNodeXml = createWordElement(doc, 'w:p');
    newNodeXml.setAttribute('data-astra-id', newId);
    const pPr = createWordElement(doc, 'w:pPr');
    const pBdr = createWordElement(doc, 'w:pBdr');
    const bottom = createWordElement(doc, 'w:bottom');

    const lineStyle = op.lineStyle || 'single';
    const color = op.color ? requireColour('color', op.color, { allowAuto: true }) : 'CBD5E1';
    const thickness = op.thickness !== undefined ? String(op.thickness) : '12';

    bottom.setAttribute('w:val', lineStyle);
    bottom.setAttribute('w:sz', thickness);
    bottom.setAttribute('w:space', '1');
    bottom.setAttribute('w:color', color);
    pBdr.appendChild(bottom);
    pPr.appendChild(pBdr);

    if (op.spacingBefore !== undefined || op.spacingAfter !== undefined) {
      const sp = createWordElement(doc, 'w:spacing');
      if (op.spacingBefore !== undefined) sp.setAttribute('w:before', String(requireTwips('spacingBefore', op.spacingBefore)));
      if (op.spacingAfter !== undefined) sp.setAttribute('w:after', String(requireTwips('spacingAfter', op.spacingAfter)));
      pPr.appendChild(sp);
    }
    newNodeXml.appendChild(pPr);
    createdElements.push({ xml: newNodeXml, id: newId, type: 'paragraph' });
  } else if (insertType === 'table') {
    // R-42: fail closed on bad caption args before mutating the document,
    // so a rejected caption never leaves a half-captioned table behind.
    // Creation itself is delegated to setCaption below (single honor site).
    const insertCapPosRaw = op.captionPosition;
    if (insertCapPosRaw !== undefined && String(insertCapPosRaw) !== 'above' && String(insertCapPosRaw) !== 'below') {
      throw new Error(
        `E_VALIDATION: insert table captionPosition must be 'above'|'below' (got '${String(insertCapPosRaw)}'). ` +
          `Remedy: pass captionPosition:'above' (default) or captionPosition:'below' with captionText; run \`astra inspect\` to list anchor ids.`
      );
    }
    const insertCapTextRaw = op.captionText;
    if (insertCapTextRaw !== undefined && String(insertCapTextRaw).trim() === '') {
      throw new Error(
        `E_VALIDATION: insert table captionText must be a non-empty string (got '${String(insertCapTextRaw)}'). ` +
          `Remedy: pass captionText as a non-empty string (e.g. captionText:'Table 1: Results'); run \`astra inspect\` to list anchor ids.`
      );
    }
    const newNodeXml = createWordElement(doc, 'w:tbl');
    newNodeXml.setAttribute('data-astra-id', newId);
    const tblPr = createWordElement(doc, 'w:tblPr');
    // Guide tables.borderColor when it is a usable hex colour, else a light grey. `auto` is drawn black by Word.
    const tableBorderColor = resolveTableBorderColor(guide);
    const tblBorders = createWordElement(doc, 'w:tblBorders');
    ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].forEach(border => {
      const b = createWordElement(doc, `w:${border}`);
      b.setAttribute('w:val', 'single');
      b.setAttribute('w:sz', '4');
      b.setAttribute('w:space', '0');
      b.setAttribute('w:color', tableBorderColor);
      tblBorders.appendChild(b);
    });
    const tblStyle = createWordElement(doc, 'w:tblStyle');
    tblStyle.setAttribute('w:val', 'TableGrid');
    tblPr.appendChild(tblStyle);
    // The table is as wide as the text area: its width in twips is the sum of the grid, set below once the grid is
    // known, and every cell carries its own width, as Word writes its own tables. Without w:tblW Word fits the
    // table to its text. With a percentage width, or without cell widths, Word lays out on screen a grid of its
    // own: rows marked as inserted or deleted came out of line with the others, and ended short of the right edge.
    const tblW = createWordElement(doc, 'w:tblW');
    tblW.setAttribute('w:w', '0');
    tblW.setAttribute('w:type', 'dxa');
    tblPr.appendChild(tblW);
    tblPr.appendChild(tblBorders);

    const flatPaddingRaw = op.cellPadding;
    const nestedPaddingRaw = (op.params as Record<string, unknown> | undefined)?.cellPadding;

    if (flatPaddingRaw !== undefined) {
      validateTableCellPadding(flatPaddingRaw);
    }
    if (nestedPaddingRaw !== undefined) {
      validateTableCellPadding(nestedPaddingRaw);
    }

    // Without padding of its own a table's rows have no space above and below the text (the Normal Table style
    // sets 0), so the text touches the lines. The default is 3 pt above and below. The sides are left to the
    // style (0.075 in), and a caller that passes cellPadding gets exactly what it asked for.
    const DEFAULT_CELL_PADDING = { top: 60, bottom: 60 };
    const cellPaddingRaw = nestedPaddingRaw !== undefined ? nestedPaddingRaw : flatPaddingRaw;
    if (cellPaddingRaw === undefined) {
      const tblCellMar = createWordElement(doc, 'w:tblCellMar');
      for (const side of ['top', 'bottom'] as const) {
        const el = createWordElement(doc, `w:${side}`);
        el.setAttribute('w:w', String(DEFAULT_CELL_PADDING[side]));
        el.setAttribute('w:type', 'dxa');
        tblCellMar.appendChild(el);
      }
      tblPr.appendChild(tblCellMar);
    }
    if (cellPaddingRaw !== undefined) {
      const pad = validateTableCellPadding(cellPaddingRaw);
      const tblCellMar = createWordElement(doc, 'w:tblCellMar');
      if (pad.top !== undefined) {
        const topEl = createWordElement(doc, 'w:top');
        topEl.setAttribute('w:w', String(pad.top));
        topEl.setAttribute('w:type', 'dxa');
        tblCellMar.appendChild(topEl);
      }
      if (pad.left !== undefined) {
        const leftEl = createWordElement(doc, 'w:left');
        leftEl.setAttribute('w:w', String(pad.left));
        leftEl.setAttribute('w:type', 'dxa');
        tblCellMar.appendChild(leftEl);
      }
      if (pad.bottom !== undefined) {
        const bottomEl = createWordElement(doc, 'w:bottom');
        bottomEl.setAttribute('w:w', String(pad.bottom));
        bottomEl.setAttribute('w:type', 'dxa');
        tblCellMar.appendChild(bottomEl);
      }
      if (pad.right !== undefined) {
        const rightEl = createWordElement(doc, 'w:right');
        rightEl.setAttribute('w:w', String(pad.right));
        rightEl.setAttribute('w:type', 'dxa');
        tblCellMar.appendChild(rightEl);
      }

      if (tblCellMar.childNodes.length > 0) {
        tblPr.appendChild(tblCellMar);
        sortChildrenBySchema(tblPr, TBLPR_CHILD_ORDER);
      }
    }

    newNodeXml.appendChild(tblPr);

    // No headers and no rows: a small starter table. Rows without headers: a table with no header row (nothing is invented). Headers without rows: a header row.
    const defaultHeaders: CellContent[] | undefined = op.headers ?? (op.rows ? undefined : ['Column 1', 'Column 2']);
    const defaultRows = op.rows ?? (op.headers ? [] : [['Data 1', 'Data 2']]);
    // Every row has the cells of the grid: a ragged table is not one Word can lay out as written.
    const widths = [...(defaultHeaders ? [defaultHeaders.length] : []), ...defaultRows.map((r) => r.length)];
    if (widths.length === 0 || widths[0] === 0 || widths.some((w) => w !== widths[0])) {
      const where = defaultHeaders ? `headers has ${defaultHeaders.length} cell(s)` : 'the first row has ' + String(defaultRows[0]?.length ?? 0) + ' cell(s)';
      const bad = defaultRows.findIndex((r) => r.length !== (defaultHeaders ? defaultHeaders.length : defaultRows[0].length));
      throw new Error(
        `E_VALIDATION: insert table needs the same number of cells in every row, and at least one (${where}${bad >= 0 ? `; rows[${bad}] has ${defaultRows[bad].length}` : ''}). ` +
          `Remedy: pass headers and rows with equal lengths; use an empty string for a cell with no text.`
      );
    }

    // ECMA-376 requires <w:tblGrid> between <w:tblPr> and <w:tr>
    const colCount = widths[0];
    const look = readInsertTableLook(op, colCount, parser);
    if (look.styleId) {
      // The style draws the lines: borders of the table's own would cover it. tblLook says that the first row is the header.
      tblStyle.setAttribute('w:val', look.styleId);
      tblPr.removeChild(tblBorders);
      const tblLook = createWordElement(doc, 'w:tblLook');
      for (const [name, on] of Object.entries({ firstRow: defaultHeaders !== undefined, lastRow: false, firstColumn: false, lastColumn: false, noHBand: false, noVBand: true })) {
        tblLook.setAttribute(`w:${name}`, on ? '1' : '0');
      }
      tblPr.appendChild(tblLook);
      sortChildrenBySchema(tblPr, TBLPR_CHILD_ORDER);
    }
    if (look.borderless) {
      // Lines of the table's own, each `nil`, go over the lines of its style.
      for (const edge of Array.from(tblBorders.childNodes) as Element[]) {
        for (const name of Array.from(edge.attributes).map((a) => a.name)) edge.removeAttribute(name);
        edge.setAttribute('w:val', 'nil');
      }
      if (!tblBorders.parentNode) tblPr.appendChild(tblBorders);
      sortChildrenBySchema(tblPr, TBLPR_CHILD_ORDER);
    }
    const tblGrid = createWordElement(doc, 'w:tblGrid');
    // The grid fills the text width of the section that the table goes into (Letter's 6.5 in when the section has no page size).
    const size = tableSizeOn(look, colCount, bodyAnchorSection.pageSetup);
    const tableWidth = size.total ?? textWidthTwipsOf(bodyAnchorSection.pageSetup);
    const colWidth = Math.round(tableWidth / colCount);
    // Columns follow the content when equal columns would cut a word, as in a narrow section (the header words first).
    const sideMargins = cellPaddingRaw === undefined ? 216 : (() => { const pad = validateTableCellPadding(cellPaddingRaw); return (pad.left ?? 108) + (pad.right ?? 108); })();
    // Widths that the caller gave are kept, and so is the size of the text then.
    const textSize = tableTextSize(parser, look.styleId ?? 'TableGrid');
    const fitted = size.widths ? undefined : fitTable(defaultHeaders?.map(longestLine), defaultRows.map((row) => row.map(longestLine)), size.total ?? colWidth * colCount, sideMargins, textSize);
    const gridWidths = size.widths ?? fitted?.widths ?? Array.from({ length: colCount }, () => colWidth);
    for (const width of gridWidths) {
      const gridCol = createWordElement(doc, 'w:gridCol');
      gridCol.setAttribute('w:w', String(width));
      tblGrid.appendChild(gridCol);
    }
    newNodeXml.appendChild(tblGrid);
    if (size.indent !== undefined) setTableIndent(newNodeXml, size.indent);
    tblW.setAttribute('w:w', String(gridWidths.reduce((a, b) => a + b, 0)));
    const newCell = (column: number): Element => {
      const tc = createWordElement(doc, 'w:tc');
      const tcPr = createWordElement(doc, 'w:tcPr');
      const tcW = createWordElement(doc, 'w:tcW');
      tcW.setAttribute('w:w', String(gridWidths[column] ?? colWidth));
      tcW.setAttribute('w:type', 'dxa');
      tcPr.appendChild(tcW);
      tc.appendChild(tcPr);
      return tc;
    };

    // Cells that compose wrote are Markdown all through, so that an escape or an entity is read in a cell that has no other mark.
    const mdCells = (op.params as Record<string, unknown> | undefined)?.mdCells === true;

    // Header Row (B-6: repeat on every page + never split across pages)
    if (defaultHeaders) {
      const headerTr = createWordElement(doc, 'w:tr');
      const headerTrPr = createWordElement(doc, 'w:trPr');
      headerTrPr.appendChild(createWordElement(doc, 'w:cantSplit'));
      headerTrPr.appendChild(createWordElement(doc, 'w:tblHeader'));
      headerTr.appendChild(headerTrPr);
      const nestedHeaderBold = (op.params as Record<string, unknown> | undefined)?.headerBold;
      const explicitHeaderBold = nestedHeaderBold !== undefined ? nestedHeaderBold : op.headerBold;
      if (explicitHeaderBold !== undefined && typeof explicitHeaderBold !== 'boolean') {
        throw new Error(
          `E_VALIDATION: insert table headerBold must be a boolean (got '${String(explicitHeaderBold)}'). ` +
            `Remedy: pass headerBold:true or headerBold:false, or omit it to follow the style guide.`
        );
      }
      const headerBold = typeof explicitHeaderBold === 'boolean' ? explicitHeaderBold : guide?.tables?.headerBold !== false;
      defaultHeaders.forEach((h, column) => {
        const tc = newCell(column);
        for (const words of paragraphsIn(h)) {
          const p = createWordElement(doc, 'w:p');
          appendMarkdownRuns(doc, p, words, { defaultBold: headerBold, ast, parser, guide, markdown: mdCells, math: true });
          tc.appendChild(p);
        }
        headerTr.appendChild(tc);
      });
      newNodeXml.appendChild(headerTr);
    }

    // Data Rows (B-6: never split a row across pages)
    defaultRows.forEach(rowCells => {
      const tr = createWordElement(doc, 'w:tr');
      const trPr = createWordElement(doc, 'w:trPr');
      trPr.appendChild(createWordElement(doc, 'w:cantSplit'));
      tr.appendChild(trPr);
      rowCells.forEach((cellText, column) => {
        const tc = newCell(column);
        for (const words of paragraphsIn(cellText)) {
          const p = createWordElement(doc, 'w:p');
          appendMarkdownRuns(doc, p, words, { defaultBold: false, ast, parser, guide, markdown: mdCells, math: true });
          tc.appendChild(p);
        }
        tr.appendChild(tc);
      });
      newNodeXml.appendChild(tr);
    });
    if (look.columnAlign) {
      for (const tr of Array.from(newNodeXml.getElementsByTagName('w:tr'))) {
        Array.from(tr.getElementsByTagName('w:tc')).forEach((tc, column) => {
          for (const p of Array.from(tc.getElementsByTagName('w:p'))) {
            let pPr = p.getElementsByTagName('w:pPr')[0];
            if (!pPr) {
              pPr = createWordElement(doc, 'w:pPr');
              p.insertBefore(pPr, p.firstChild);
            }
            const jc = createWordElement(doc, 'w:jc');
            jc.setAttribute('w:val', look.columnAlign![column]);
            pPr.appendChild(jc);
          }
        });
      }
    }
    // Keep-together chaining (explicit > guide > legacy): cantSplit +
    // tblHeader above are unconditional legacy markers (kept as-is); an
    // effective keepTogether additionally chains every row but the last with
    // keepNext so the table lays out as one block. Absent both, no keepNext
    // is written and the bytes match the legacy path exactly.
    {
      const nestedKeep = (op.params as Record<string, unknown> | undefined)?.keepTogether;
      const explicitKeep = nestedKeep !== undefined ? nestedKeep : op.keepTogether;
      if (explicitKeep !== undefined && typeof explicitKeep !== 'boolean') {
        throw new Error(
          `E_VALIDATION: insert table keepTogether must be a boolean (got '${String(explicitKeep)}'). ` +
            `Remedy: pass keepTogether:true to chain rows with keepNext, or omit it for legacy markers.`
        );
      }
      const effectiveKeep = typeof explicitKeep === 'boolean'
        ? explicitKeep
        : guide?.tables?.keepTogether === true;
      if (effectiveKeep) {
        const builtRows = Array.from(newNodeXml.childNodes).filter(
          (k) => (k as Element).nodeType === 1 && (k as Element).tagName === 'w:tr',
        ) as Element[];
        builtRows.forEach((tr, rIdx) => {
          if (rIdx === builtRows.length - 1) return;
          for (const tc of Array.from(tr.childNodes).filter(
            (k) => (k as Element).nodeType === 1 && (k as Element).tagName === 'w:tc',
          ) as Element[]) {
            let ps = Array.from(tc.childNodes).filter(
              (k) => (k as Element).nodeType === 1 && (k as Element).tagName === 'w:p',
            ) as Element[];
            if (ps.length === 0) {
              const p = createWordElement(doc, 'w:p');
              tc.appendChild(p);
              ps = [p];
            }
            for (const p of ps) {
              let pPr = Array.from(p.childNodes).find(
                (k) => (k as Element).nodeType === 1 && (k as Element).tagName === 'w:pPr',
              ) as Element | undefined;
              if (!pPr) {
                pPr = createWordElement(doc, 'w:pPr');
                p.insertBefore(pPr, p.firstChild);
              }
              if (!pPr.getElementsByTagName('w:keepNext')[0]) {
                pPr.appendChild(createWordElement(doc, 'w:keepNext'));
                sortChildrenBySchema(pPr, PPR_CHILD_ORDER);
              }
            }
          }
        });
      }
    }
    if (fitted?.size !== undefined) {
      setTextSize(doc, newNodeXml, fitted.size);
      warnings.push(`table text set to ${fitted.size / 2} pt, smaller than the ${textSize / 2} pt around it, so that no word breaks in its narrow columns`);
    }
    if (fitted?.broken) warnings.push(`the longest words of the table do not fit side by side even at ${(fitted.size ?? textSize) / 2} pt, so a word breaks: use fewer columns or a wider section`);
    createdElements.push({ xml: newNodeXml, id: newId, type: 'table' });
  } else if (insertType === 'xml') {
    if (!op.xml || !op.xml.trim()) {
      throw new InsertValidationError(
        "Insert operation of type 'xml' requires a non-empty 'xml' string property",
        "Provide a valid OOXML XML fragment string in the 'xml' property."
      );
    }
    const xmlContent = op.xml.trim();
    // Single detector for the whole codebase: route through the central
    // XXE assert. assertNoXxe throws a plain Error, so re-wrap into the
    // coded fail-closed contract this operation guarantees.
    try {
      assertNoXxe(xmlContent, 'insert xml fragment');
    } catch {
      throw new InsertValidationError(
        'Security Error: XXE / DTD entity declarations are strictly prohibited',
        'Remove <!DOCTYPE and <!ENTITY declarations from the XML content.'
      );
    }
    // Strict well-formedness pre-check: the lenient parser silently repairs
    // a missing final '>' (e.g. '...</w:p' becomes '...</w:p>') with no
    // warning. Truncated input never ends exactly at a tag boundary close.
    if (!xmlContent.endsWith('>')) {
      throw new InsertValidationError(
        'Malformed or truncated XML (input does not end with a closing ">")',
        'Ensure the XML fragment is well-formed with matching opening and closing tags and valid OOXML structure.'
      );
    }
    const wrappedXml = `<root xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ` +
      `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
      `xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ` +
      `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
      `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
      `xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ` +
      `xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ` +
      `xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" ` +
      `xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ` +
      `xmlns:v="urn:schemas-microsoft-com:vml" ` +
      `xmlns:o="urn:schemas-microsoft-com:office:office" ` +
      `xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">${xmlContent}</root>`;

    let parseErrorMsg = '';
    let parsedDoc: Document | null = null;
    try {
      parsedDoc = new DOMParser({
        errorHandler: {
          warning: (w: unknown) => {
            if (!parseErrorMsg) parseErrorMsg = String(w);
          },
          error: (e: unknown) => {
            if (!parseErrorMsg) parseErrorMsg = String(e);
          },
          fatalError: (f: unknown) => {
            if (!parseErrorMsg) parseErrorMsg = String(f);
          }
        }
      }).parseFromString(wrappedXml, 'text/xml');
    } catch (e: unknown) {
      if (!parseErrorMsg) parseErrorMsg = e instanceof Error ? e.message : String(e);
    }

    if (parseErrorMsg) {
      throw new InsertValidationError(
        `Malformed or truncated XML (${parseErrorMsg.trim().replace(/\r?\n|\r/g, ' ')})`,
        'Ensure the XML fragment is well-formed with matching opening and closing tags and valid OOXML structure.'
      );
    }

    if (!parsedDoc || !parsedDoc.documentElement) {
      throw new InsertValidationError(
        'Failed to parse XML fragment (document is empty or invalid)',
        'Ensure the XML fragment is well-formed with matching opening and closing tags and valid OOXML structure.'
      );
    }

    const parseErrors = parsedDoc.getElementsByTagName('parsererror');
    if (parseErrors.length > 0) {
      const detail = parseErrors[0].textContent?.trim().replace(/\r?\n|\r/g, ' ') || 'XML parser error';
      throw new InsertValidationError(
        `Malformed XML in insert operation (${detail})`,
        'Ensure the XML fragment is well-formed with matching opening and closing tags and valid OOXML structure.'
      );
    }

    // Parser-normalization net: the lenient parser folds '<!doctype' (any
    // case) into a real DocumentType node without emitting any error, so a
    // declaration smuggled past the raw guard would otherwise be dropped
    // silently here while its sibling payload is imported. Any surviving
    // doctype/entity node fails closed.
    const hasDeclarationNode = (() => {
      // Duck-typed DOM walk: parsedDoc children are xmldom nodes, which the
      // imported AST Node type does not describe (no nodeType/childNodes).
      interface DomWalkNode {
        nodeType?: number;
        childNodes?: ArrayLike<DomWalkNode> | null;
      }
      const stack: DomWalkNode[] = [parsedDoc as unknown as DomWalkNode];
      while (stack.length > 0) {
        const cur = stack.pop();
        if (!cur) continue;
        if (cur.nodeType === 10 || cur.nodeType === 5) return true;
        const kids = cur.childNodes;
        if (kids) {
          for (let i = 0; i < kids.length; i++) stack.push(kids[i]);
        }
      }
      return false;
    })();
    if ((parsedDoc as Document).doctype || hasDeclarationNode) {
      throw new InsertValidationError(
        'Security Error: XXE / DTD entity declarations are strictly prohibited',
        'Remove <!DOCTYPE and <!ENTITY declarations from the XML content.'
      );
    }

    const rootElements: Element[] = [];
    const childNodes = parsedDoc.documentElement.childNodes;
    for (let i = 0; i < childNodes.length; i++) {
      const child = childNodes[i];
      if (child.nodeType === 1) { // Node.ELEMENT_NODE
        rootElements.push(child as Element);
      } else if (child.nodeType === 3 && child.nodeValue && child.nodeValue.trim().length > 0) {
        throw new InsertValidationError(
          `Malformed XML fragment: non-whitespace text found outside elements ('${child.nodeValue.trim().slice(0, 50)}')`,
          'Wrap all text in valid OOXML elements such as <w:p><w:r><w:t>...</w:t></w:r></w:p>.'
        );
      }
    }

    if (rootElements.length === 0) {
      throw new InsertValidationError(
        `No valid XML element found in provided 'xml' string. Provided: ${xmlContent.substring(0, 100)}`,
        'Provide at least one valid OOXML element (e.g. <w:p>...</w:p>).'
      );
    }

    // P0-13: Validate all root elements and their descendants belong to valid OOXML namespaces
    for (const el of rootElements) {
      validateAllOxmlElements(el);
    }

    for (let k = 0; k < rootElements.length; k++) {
      const rootEl = rootElements[k];
      const imported = doc.importNode(rootEl, true) as Element;
      let elemId: string;
      if (k === 0 && op.id) {
        elemId = op.id;
      } else {
        const existingId = imported.getAttribute('data-astra-id');
        if (existingId && !astNodeIds.has(existingId)) {
          elemId = existingId;
        } else if (op.id) {
          elemId = `${op.id}_${k}`;
        } else {
          elemId = mintInsertId(`${deriveInsertSeed(op)}:xml:${k}`, astNodeIds, '_bk_new');
        }
      }
      imported.setAttribute('data-astra-id', elemId);
      astNodeIds.add(elemId);
      const isTable = imported.tagName === 'w:tbl' || imported.localName === 'tbl';
      createdElements.push({
        xml: imported,
        id: elemId,
        type: isTable ? 'table' : 'paragraph'
      });
    }
  } else {
    throw new Error(
      `Unsupported insert type '${insertType}'. ` +
      `Supported: paragraph, pageBreak, sectionBreak, table, xml, divider, horizontalRule. ` +
      (String(insertType).toLowerCase() === 'heading'
        ? `A heading is a paragraph with a heading style: insert type 'paragraph' with an id, then apply the style in the same batch with {action:'namedStyle',operation:'apply',styleName:'Heading 1',target:<that id>} (Heading 2, Heading 3 for lower levels). `
        : ``) +
      `Re-read the current structure with inspect_document and retry with a supported type.`
    );
  }

  // Every insert root (paragraph-style w:p roots, table-cell w:p
  // descendants, caller-supplied xml fragments) leaves here with valid
  // w14:paraIds already stamped; caller-supplied valid ids are preserved.
  const usedParaIds = paraIdCache?.set ?? scanUsedParaIds(doc);
  if (paraIdCache) paraIdCache.set = usedParaIds;

  // Tracking: every block this insert made is a new block. Its runs go in w:ins, its paragraph marks are inserted
  // and its table rows are inserted, so Reject All removes it whole.
  if (trackOn) {
    const stamp = resolveRevisionStamp(op.author, op.date, ast.settings.defaultAuthor);
    for (const item of createdElements) {
      trackedIds.push(...trackInsertedBlock(item.xml, { author: stamp.author, date: stamp.date, next: () => takeRevisionId(ast) }));
    }
    trackedWrapped = trackedIds.length > 0;
  }

  const baseSeed = deriveInsertSeed(op);
  for (let k = 0; k < createdElements.length; k++) {
    const item = createdElements[k];
    const seed = k === 0 ? baseSeed : `${baseSeed}:${k}`;
    stampMissingParaIds(item.xml, doc, seed, usedParaIds);
  }

  // Create AST Nodes
  const createdNodes: Node[] = [];
  for (let k = 0; k < createdElements.length; k++) {
    const item = createdElements[k];
    const xmlStr = new XMLSerializer().serializeToString(item.xml);
    // A node states its text as a file that is read again would: a break and a formula are part of it, marks are not.
    const text = (insertType === 'paragraph' && op.text && op.markdown !== true)
      ? op.text
      : item.type === 'paragraph' ? textWithMath(item.xml) : (item.xml.textContent || '');
    const newNode: Node = {
      id: item.id,
      type: item.type,
      xml: item.xml,
      metadata: {
        text,
        hasCitation: false,
        hasComment: false,
        hasBookmark: codeBookmarkId !== null,
        hasTrackedChanges: trackedWrapped,
        hasEquation: false,
        hasField: false,
        hasImage: false,
        hasHyperlink: false,
        ...(insertedStyleId !== undefined && item.type === 'paragraph' ? { namedStyle: insertedStyleId } : {})
      },
      version: 1,
      checksum: calculateNodeChecksumSync(xmlStr)
    };
    createdNodes.push(newNode);
  }

  // The section the new blocks end up in: the anchor's, unless they go after
  // that section's break paragraph, which puts them in the next one.
  let placedSection: Section | undefined = anchorSection ?? undefined;

  // Insert into DOM and AST. Header/footer targets append to the part
  // (call order = part order) and never touch body sections or the anchor
  // chain; the body path below is unchanged.
  if (toHeaderFooter) {
    appendElementsToHeaderFooter(
      ast,
      parser,
      createdElements.map((item) => item.xml),
      { targetType: hfTarget.target as 'header' | 'footer', pageType: hfTarget.pageType, sectionIndex: hfTarget.sectionIndex }
    );
  } else if (op.position === 'before') {
    const placeBefore = blockPlacementAnchor(bodyAnchorNode.xml as Element, 'before', bodyAnchorNode.id);
    for (const node of createdNodes) {
      placeBefore.parentNode?.insertBefore(node.xml, placeBefore);
    }
    bodyAnchorSection.nodes.splice(anchorIndex, 0, ...createdNodes);
  } else {
    const from = blockPlacementAnchor(bodyAnchorNode.xml as Element, 'after', bodyAnchorNode.id);
    const point = appendPoint(ast, bodyAnchorNode, from, isCaptionParagraph);
    const effectiveAnchor = point.node;
    let prevXml = point.xml;

    for (const node of createdNodes) {
      prevXml.parentNode?.insertBefore(node.xml, prevXml.nextSibling);
      prevXml = node.xml;
    }

    let effSection: Section = bodyAnchorSection;
    // The anchor was found by id above: when the new content follows that very block, its place is known already.
    let effIdx = bodyAnchorSection.nodes[anchorIndex] === effectiveAnchor && effectiveAnchor.id === op.anchor
      ? anchorIndex
      : bodyAnchorSection.nodes.findIndex((n: Node) => n.id === effectiveAnchor.id);
    if (effIdx === -1) {
      for (const s of ast.sections) {
        const i = s.nodes.findIndex((n: Node) => n.id === effectiveAnchor.id);
        if (i !== -1) {
          effSection = s;
          effIdx = i;
          break;
        }
      }
    }
    const insertIndex = effIdx !== -1 ? effIdx + 1 : anchorIndex + 1;
    placedSection = insertIntoSection(ast.sections, effSection, insertIndex, createdNodes);
    rememberAfter(bodyAnchorNode, createdNodes, op);
  }

  // B-2: the break paragraph delimits sections — nodes after it move to a new
  // section (mirrors section.split; the break itself terminates the first).
  if (insertType === 'sectionBreak') {
    const breakNode = createdNodes[0];
    if (!toHeaderFooter) finishSectionBreak(breakNode.xml as Element, () => takeRevisionId(ast));
    const breakSection = placedSection ?? bodyAnchorSection;
    const breakIdx = breakSection.nodes.findIndex((n: Node) => n.id === breakNode.id);
    const secIdx = ast.sections.indexOf(breakSection);
    const newNodes = breakSection.nodes.splice(breakIdx + 1);
    const newSection: Section = {
      id: pendingSectionId(ast.sections),
      heading: null,
      nodes: newNodes,
      version: 1,
      pageSetup: { ...(breakSection.pageSetup || {}) }
    };
    ast.sections.splice(secIdx + 1, 0, newSection);
    breakSection.version += 1;
    // The columns asked for are those of the text that follows the break.
    if (columns !== undefined && !toHeaderFooter) {
      const set = executeSection({ action: 'section', operation: 'setColumns', sectionIndex: secIdx + 2, columns, ...(spacing !== undefined ? { spacing } : {}) }, ast, parser);
      warnings.push(...(set?.warnings ?? []));
    }
  }

  // Header/footer content lives in the part, not in section nodes, so its
  // ids stay out of the body node map (id lookups resolve body nodes).
  if (parser && !toHeaderFooter) {
    for (const node of createdNodes) {
      parser.nodeMap?.set(node.id, node.xml);
    }
  }

  // R-42: honor insert-time table captions through the single setCaption
  // path (operations/table.ts, adjacent to updateCell) — no duplicate
  // caption logic here. Runs after DOM+AST placement so setCaption sees
  // the table in final order and writes the sibling paragraph once.
  const captioned = op.captionText !== undefined && String(op.captionText).trim() !== '';
  if (insertType === 'table' && !captioned && (op.label !== undefined || op.startAt !== undefined)) {
    throw toError('E_VALIDATION', 'a label numbers a caption, and there is none', 'pass captionText with label.');
  }
  if (insertType === 'table' && captioned) {
    const tableNodeId = createdNodes.length > 0 ? createdNodes[0].id : newId;
    executeTable({
      action: 'table',
      target: tableNodeId,
      params: {
        op: 'setCaption',
        captionText: String(op.captionText),
        captionPosition: op.captionPosition ?? 'above',
        ...(op.trackChanges !== undefined ? { trackChanges: op.trackChanges } : {}),
        ...(op.author !== undefined ? { author: op.author } : {}),
        ...(op.label !== undefined ? { label: op.label } : {}),
        ...(op.startAt !== undefined ? { startAt: op.startAt } : {}),
      },
    }, ast, guide, parser);
  }
  if (trackedIds.length || warnings.length) return { ...(trackedIds.length ? { revisionIds: trackedIds } : {}), ...(warnings.length ? { warnings } : {}) };
}
