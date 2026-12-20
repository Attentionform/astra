import { TABLE_SUBOP_KEYS } from '../operation-params';
import { blockText, visibleText } from '../ooxml/paragraph-text';
import { sidesOf } from '../page/size';
import { parseLength } from '../page/length';
import { cellParagraphs } from '../ooxml/cell-paragraphs';
import { writeParagraphText } from '../ooxml/run-model';
import { setCellText } from './cell-text';
import { DocumentAST, Node, calculateNodeChecksumSync } from '../ast';
import { BaseOperation, findNode, validateVersion } from './base';
import { cellsInRange, parseCellRange } from './table-range';
import { findMatchSpans } from './style';
import type { StyleGuideConfig } from '../style-guide/types';
import { XMLSerializer } from '@xmldom/xmldom';
import * as crypto from 'crypto';
import { resolveReproducibleMode } from '../zip-hardening';
import { ensureTableGrid, sortChildrenBySchema, RPR_CHILD_ORDER, TCPR_CHILD_ORDER, TRPR_CHILD_ORDER, TBLPR_CHILD_ORDER, TBLBORDERS_CHILD_ORDER, PPR_CHILD_ORDER } from '../ooxml/schema-order';
import { createWordElement } from '../ooxml/ns';
import { resolveRevisionStamp } from '../ooxml/track-changes-emitter';
import { renumberRevisions, trackDeletedCell, trackDeletedRow, trackInsertedBlock, trackInsertedCell, trackInsertedRow, trackInsertedRuns } from '../ooxml/tracked-marks';
import { trackRowReplacements } from '../ooxml/row-replacement';
import { toError } from '../errors';
import { takeRevisionId } from '../ooxml/revision-ids';
import { applyRowHeights, applyTableWidth, parseRowHeights, parseTableWidth, setTableIndent } from './table-layout';
import { rowLike } from './table-row';
import { deleteTableRow, mergeCellRange, setCellLayout, splitTableCell } from './table-merge';
import { addGridColumn, deleteGridColumn, setGridColumnWidth, setGridColumnWidths } from './table-columns';
import { cellCovering, readTableGrid, rowCells, tableRows } from '../ooxml/table-grid';
import { BORDER_LINES, colourForms, requireBorderSize, requireColour, resolveColourInput } from './colour';
import { assertNumbered, captionKindOf, numberCaption } from './reference';
import { captionIsRewritten, keepWithNext, writeMarkedCaption } from './caption-text';
import { textWithMath } from '../ooxml/math-text';
import { sharesToTwips } from './insert-table-look';
import { textWidthTwipsOf } from './chart-size';
import type { DocxParser } from '../parser';

function isTableReproducible(): boolean {
  try {
    return resolveReproducibleMode(undefined);
  } catch {
    return true;
  }
}

function tableCaptionHash8(input: string): string {
  try {
    return crypto.createHash('sha256').update(input).digest('hex').slice(0, 8);
  } catch {
    return '00000000';
  }
}

function directChildren(parent: Element, tagName: string): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const child = parent.childNodes[i];
    if (child.nodeType === 1 && (child as Element).tagName === tagName) {
      out.push(child as Element);
    }
  }
  return out;
}

// OP-10 helpers: a logical column index is not the physical w:tc index when
// cells span multiple grids (w:gridSpan) or merge horizontally (w:hMerge).
function getCellGridSpan(tc: Element): number {
  const tcPr = directChildren(tc, 'w:tcPr')[0];
  if (!tcPr) return 1;
  const gs = tcPr.getElementsByTagName('w:gridSpan')[0] as Element | undefined;
  if (!gs) return 1;
  const v = parseInt(gs.getAttribute('w:val') || '1', 10);
  return Number.isFinite(v) && v > 0 ? v : 1;
}

function getHMergeVal(tc: Element): string | null {
  const tcPr = directChildren(tc, 'w:tcPr')[0];
  if (!tcPr) return null;
  const hm = tcPr.getElementsByTagName('w:hMerge')[0] as Element | undefined;
  if (!hm) return null;
  // Per ECMA-376 a bare <w:hMerge/> means continue.
  return hm.getAttribute('w:val') || 'continue';
}

/** Line styles of a Word table border that setBorder writes. */

export function findLogicalTableCell(tr: Element, colIndex: number): { tc?: Element; isCover?: boolean; logicalWidth: number } {
  const cells = rowCells(tr);
  let logical = 0;
  let targetTc: Element | undefined;
  let isCover = false;
  for (let ci = 0; ci < cells.length; ci++) {
    const cand = cells[ci];
    const hMerge = getHMergeVal(cand);
    const isContinue = hMerge !== null && hMerge !== 'restart';
    if (isContinue) {
      if (logical === colIndex) {
        isCover = true;
      }
      logical += 1;
      continue;
    }
    const span = getCellGridSpan(cand);
    if (colIndex >= logical && colIndex < logical + span) {
      targetTc = cand;
    }
    logical += span;
  }
  return { tc: targetTc, isCover, logicalWidth: logical };
}

export function resolveTableCell(tr: Element, colIndex: number, opName: string): Element {
  const { tc, isCover, logicalWidth } = findLogicalTableCell(tr, colIndex);
  if (isCover) {
    throw new Error(
      `E_VALIDATION: ${opName} column index ${shown(colIndex)} targets a merged cover cell (hMerge continue) and is not directly editable; target the merge restart instead.`
    );
  }
  if (!tc) {
    throw new Error(
      `E_VALIDATION: ${opName} column index ${shown(colIndex)} out of bounds (row has ${logicalWidth} logical columns). Remedy: pass colIndex in [1, ${logicalWidth}], counting from 1.`
    );
  }
  return tc;
}

/**
 * Contrast guardrail for shaded cells (WCAG 2.x AA, normal text).
 * Shading a cell with a dark fill while its text stays dark is a
 * readability defect, so setCellShading/setShading WARN instead of failing:
 * the fill is still written, and the warning is returned in the op result
 * (typed `warnings` array) so callers and tests can assert it. Library code
 * stays silent: no stdout/stderr logging (CLI remains the logging surface).
 *
 * Threshold: 4.5:1 — WCAG 2.0/2.1 success criterion 1.4.3 (AA) for normal
 * text. Deliberately NOT 3:1 (AA large-text only) and NOT 7:1 (AAA):
 * table body text is normal-size running text, so AA normal-text applies.
 */
export const TABLE_CONTRAST_MIN_RATIO = 4.5;

function srgbChannelToLinear(channel: number): number {
  const s = channel / 255;
  // WCAG 2.x linearization (0.03928 cutoff per the 2.0/2.1 formula).
  return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
}

/**
 * Relative luminance per WCAG 2.x (0 = black, 1 = white).
 * Input: 6 hex digits with optional leading '#'.
 */
export function hexToRelativeLuminance(hex: string): number {
  const h = hex.replace(/^#/, '');
  const r = parseInt(h.slice(0, 2), 16);
  const g = parseInt(h.slice(2, 4), 16);
  const b = parseInt(h.slice(4, 6), 16);
  return 0.2126 * srgbChannelToLinear(r) + 0.7152 * srgbChannelToLinear(g) + 0.0722 * srgbChannelToLinear(b);
}

/** WCAG contrast ratio of two 6-digit hex colors, in [1, 21]. */
export function contrastRatio(firstHex: string, secondHex: string): number {
  const l1 = hexToRelativeLuminance(firstHex);
  const l2 = hexToRelativeLuminance(secondHex);
  const [hi, lo] = l1 >= l2 ? [l1, l2] : [l2, l1];
  return (hi + 0.05) / (lo + 0.05);
}

/** Wrappers whose runs are part of the paragraph's text: links, revisions, inline content controls, smart tags and simple fields. */
const RUN_WRAPPERS = ['w:hyperlink', 'w:ins', 'w:del', 'w:moveFrom', 'w:moveTo', 'w:sdt', 'w:smartTag', 'w:customXml', 'w:fldSimple'];

/** The runs of a paragraph, those inside its wrappers included, in no fixed order. */
function paragraphRuns(p: Element): Element[] {
  const runs: Element[] = [...directChildren(p, 'w:r')];
  for (const tag of RUN_WRAPPERS) {
    for (const wrap of directChildren(p, tag)) {
      const wRuns = wrap.getElementsByTagName('w:r');
      for (let i = 0; i < wRuns.length; i++) runs.push(wRuns[i] as Element);
    }
  }
  return runs;
}

/**
 * First explicit 6-digit w:color in a cell's OWN paragraphs (those in content
 * controls included — never descends into a nested table), or null when the
 * cell relies on the default. Callers treat null as black ('000000'):
 * w:color="auto" and absent color both render as black on a light page.
 */
function firstExplicitCellTextColor(tc: Element): string | null {
  for (const p of cellParagraphs(tc)) {
    const runs = paragraphRuns(p);
    for (const r of runs) {
      const rPr = directChildren(r, 'w:rPr')[0];
      const colorEl = rPr?.getElementsByTagName('w:color')[0] as Element | undefined;
      const v = colorEl?.getAttribute('w:val');
      if (v && /^[0-9A-Fa-f]{6}$/.test(v)) return v.toUpperCase();
    }
  }
  return null;
}

/**
 * Pushes a low-contrast warning into `warnings` when fill vs text fails
 * TABLE_CONTRAST_MIN_RATIO. Never throws — the shading op still applies;
 * the warning is advisory. `seen` dedupes identical fill/text pairs so
 * whole-table shading warns once, not per cell. Silent by design: the
 * typed `warnings` array is the channel (no stderr logging).
 */
function warnIfLowContrast(
  warnings: string[],
  seen: Set<string>,
  fill: string,
  textColor: string,
  where: string
): void {
  const key = `${fill}:${textColor}`;
  if (seen.has(key)) return;
  const ratio = contrastRatio(textColor, fill);
  if (ratio < TABLE_CONTRAST_MIN_RATIO) {
    seen.add(key);
    const msg =
      `Table contrast warning: fill #${fill} with text #${textColor} at ${where} ` +
      `has contrast ${ratio.toFixed(2)}:1 below WCAG AA (${TABLE_CONTRAST_MIN_RATIO}:1). ` +
      `Remedy: use a lighter fill or a light text color (e.g. FFFFFF).`;
    warnings.push(msg);
  }
}

/**
 * Text colour for a fill that the cell's current text cannot be read on: white or black, whichever
 * contrasts more. Returns undefined when the current text (an explicit colour on the cell, else the
 * default black) already meets WCAG AA on the fill, so a readable cell is never repainted.
 */
function autoTextForFill(fill: string, current: string | null | undefined): string | undefined {
  if (!/^[0-9A-Fa-f]{6}$/.test(fill)) return undefined;
  if (contrastRatio((current ?? '000000').toUpperCase(), fill.toUpperCase()) >= TABLE_CONTRAST_MIN_RATIO) return undefined;
  return contrastRatio('FFFFFF', fill.toUpperCase()) > contrastRatio('000000', fill.toUpperCase()) ? 'FFFFFF' : '000000';
}

/**
 * The text colour for a table header on a fill: none when the dark body text reads on it, else the text colour of the guide when that reads,
 * else white or black, whichever contrasts more. `changed` is true when the guide's own text colour is not the one used.
 */
export function headerTextChoice(fill: string, guideText: string | undefined): { text: string | undefined; changed: boolean } {
  const f = fill.toUpperCase();
  const g = guideText?.replace(/^#/, '').toUpperCase();
  const guide = g && /^[0-9A-F]{6}$/.test(g) ? g : undefined;
  if (contrastRatio('000000', f) >= TABLE_CONTRAST_MIN_RATIO) return { text: undefined, changed: guide !== undefined && contrastRatio(guide, f) < TABLE_CONTRAST_MIN_RATIO };
  if (guide && contrastRatio(guide, f) >= TABLE_CONTRAST_MIN_RATIO) return { text: guide, changed: false };
  return { text: contrastRatio('FFFFFF', f) > contrastRatio('000000', f) ? 'FFFFFF' : '000000', changed: guide !== undefined };
}

/** Says which text colour was chosen for a fill, so the change is never hidden. One note per fill/text pair. */
function noteAutoText(warnings: string[], seen: Set<string>, fill: string, text: string, where: string): void {
  const key = `auto:${fill}:${text}`;
  if (seen.has(key)) return;
  seen.add(key);
  warnings.push(
    `Table note: text set to #${text} at ${where} because black text is not readable on fill #${fill} ` +
      `(contrast ${contrastRatio(text, fill).toFixed(2)}:1). Pass textColor to choose another colour.`
  );
}

/**
 * Paints an explicit text color onto every run of a cell's OWN paragraphs
 * (those in content controls included — never into a nested table). Cells without runs
 * are left alone (no empty-run synthesis); the caller still reports the
 * intended color through the contrast guardrail.
 */
function paintCellTextColor(tc: Element, doc: Document, normColor: string): void {
  let ps = cellParagraphs(tc);
  if (ps.length === 0) {
    const p = createWordElement(doc, 'w:p');
    tc.appendChild(p);
    ps = [p];
  }
  for (const p of ps) {
    const runs = paragraphRuns(p);
    for (const r of runs) {
      let rPr = directChildren(r, 'w:rPr')[0];
      if (!rPr) {
        rPr = createWordElement(doc, 'w:rPr');
        r.insertBefore(rPr, r.firstChild);
      }
      let colorEl = rPr.getElementsByTagName('w:color')[0];
      if (!colorEl) {
        colorEl = createWordElement(doc, 'w:color');
        rPr.appendChild(colorEl);
      }
      (colorEl as Element).setAttribute('w:val', normColor);
      sortChildrenBySchema(rPr, RPR_CHILD_ORDER);
    }
  }
}

function refreshTableNode(node: Node, tblEl: Element): void {
  // Ensure ECMA-376 compliant tblGrid exists
  if (tblEl.ownerDocument) {
    ensureTableGrid(tblEl);
  }
  node.metadata.text = visibleText(tblEl);
  const grid = readTableGrid(tblEl);
  node.metadata.tableDimensions = { rows: grid.rows.length, cols: grid.columns };
  node.version += 1;
  node.checksum = calculateNodeChecksumSync(new XMLSerializer().serializeToString(tblEl));
}
export type TableParams =
  | { op: "updateCell", rowIndex: number, colIndex: number, text: string, removeFields?: boolean }
  | { op: "setCaption", captionText: string, captionPosition?: string }
  | { op: "addRow", afterIndex?: number, cells?: string[] }
  | { op: "deleteRow", index: number }
  | { op: "addColumn", afterIndex: number, width?: number }
  | { op: "deleteColumn", index: number }
  | { op: "mergeCells", fromRow: number, fromCol: number, toRow: number, toCol: number }
  | { op: "splitCell", rowIndex: number, colIndex: number, columns?: number, rows?: number }
  | { op: "setCellShading", rowIndex: number, colIndex: number, fill: string }
  | { op: "setRowHeight", rowIndex: number, height: number, rule?: string }
  | { op: "setCellAlignment", rowIndex?: number, colIndex?: number, align: string }
  | { op: 'setTableAlignment'; align?: string; alignment?: string; [k: string]: unknown }
  | { op: "setCellPadding", rowIndex?: number, colIndex?: number, padding: number | { top?: number; left?: number; bottom?: number; right?: number } }
  | { op: "setCellTextColor", rowIndex?: number, colIndex?: number, color: string }
  | { op: "setKeepTogether" }
  | { op: "setColumnWidths", widths: number[] | string[] }
  | { op: "setBorder" }
  | { op: "setShading" };

/**
 * Change a table: cells, rows, columns, merging, borders, shading, widths and heights, alignment, captions and the repeating header row (`action: 'table'`). `operation` picks the kind of change. Many fields have a short alias that is also accepted inside `params`.
 */
export interface TableOperation extends BaseOperation {
  action: 'table';
  /** Table node id (e.g. 't_3F2A9C1B'). Alias: tableId. */
  target?: string;
  tableId?: string;
  /** Op name may be given here instead of params.op. */
  operation?: string;
  /** Short alias for operation (flat or nested in params). */
  op?: string;
  trackChanges?: boolean;
  params?: Record<string, unknown>;
  /** Flat aliases accepted when params is omitted. */
  rowIndex?: number;
  colIndex?: number;
  /** Alias for colIndex (accepted flat and nested in params; colIndex wins when both present). */
  columnIndex?: number;
  /** Short aliases for rowIndex/colIndex (accepted flat and nested in params). */
  row?: number;
  col?: number;
  text?: string;
  /** updateCell: lets the edit replace a field, such as a page reference, with plain text. */
  removeFields?: boolean;
  /** Caption text for setCaption (flat alias; also accepted nested in params). */
  captionText?: string;
  /** setCaption: makes the number of the caption a field, under this name, so that references can cite it. */
  label?: string;
  /** With `label`: the number this caption takes; the later ones count on from it. */
  startAt?: number;
  /** Caption placement for setCaption: 'above' (default) | 'below'. */
  captionPosition?: string;
  afterIndex?: number;
  cells?: string[];
  index?: number;
  fill?: string;
  headerFill?: string;
  zebra?: boolean;
  height?: number;
  rule?: string;
  /** Horizontal cell alignment for setCellAlignment (flat alias; 'left'|'center'|'right'). */
  align?: string;
  /** Alias for align (flat alias for setCellAlignment). */
  alignment?: string;
  /** Cell padding for setCellPadding: uniform DXA number or per-side object. */
  padding?: number | { top?: number; left?: number; bottom?: number; right?: number };
  /** Attribution for a tracked updateCell: author (else settings.defaultAuthor) and ISO 8601 date (else now). */
  author?: string;
  date?: string;
  /** Text color for setShading header cells / setCellShading: 6 hex digits with optional leading '#' (flat alias; also nested in params). */
  textColor?: string;
  /** Text color for setCellTextColor: 6 hex digits with optional leading '#' (flat alias; also nested in params). */
  color?: string;
  /** Column widths for setColumnWidths: twips, or shares of the table width such as "30%" (flat alias). */
  widths?: number[] | string[];
  /** Alias for widths (flat alias for setColumnWidths). */
  columnWidths?: number[] | string[];
  /** Vertical alignment value for setVerticalAlign (flat alias). */
  vAlign?: string;
  /** Width in DXA for setColumnWidth (flat alias; `w` is the short form). */
  width?: number;
  /** Short alias for width (flat or nested in params). */
  w?: number;
  /** Merge range start/end rows/cols for mergeCells (flat or nested in params). */
  fromRow?: number;
  fromCol?: number;
  toRow?: number;
  toCol?: number;
  /** splitCell: how many columns and rows to split the cell into. (`columns` is 'scale' or 'keep' for setTableWidth.) */
  columns?: number | 'scale' | 'keep';
  rows?: number;
}

/**
 * What a table operation reports. `warnings` are advice, such as a low-contrast fill, and `revisionIds` are the tracked changes that it made.
 */
export interface TableOperationResult {
  /** Advisory warnings (e.g. low-contrast fills). Ops still apply; never a failure. */
  warnings: string[];
  /** Ids of the tracked revisions this operation created (tracked updateCell), in creation order. */
  revisionIds?: number[];
}

// Row/column short-alias precedence — uniform across updateCell/splitCell/
// deleteColumn/setCellShading/setCellAlignment/setCellPadding/setVerticalAlign
// (and the P-chain that feeds updateCell/splitCell):
//   row: raw.rowIndex > raw.row > flat.rowIndex > flat.row
//   col: raw.colIndex > raw.col > flat.colIndex > flat.col > raw.columnIndex > flat.columnIndex
// `colIndex` wins over `col` wins over `columnIndex`; nested params win over
// flat within the same name. Non-integer/negative values fail closed at call
// sites via existing E_VALIDATION checks.
function rowIndexAlias(raw: Record<string, unknown>, op: TableOperation): unknown {
  if (raw.rowIndex !== undefined) return raw.rowIndex;
  if (raw.row !== undefined) return raw.row;
  if (op.rowIndex !== undefined) return op.rowIndex;
  if (op.row !== undefined) return op.row;
  return undefined;
}

function colIndexAlias(raw: Record<string, unknown>, op: TableOperation): unknown {
  if (raw.colIndex !== undefined) return raw.colIndex;
  if (raw.col !== undefined) return raw.col;
  if (op.colIndex !== undefined) return op.colIndex;
  if (op.col !== undefined) return op.col;
  if (raw.columnIndex !== undefined) return raw.columnIndex;
  if (op.columnIndex !== undefined) return op.columnIndex;
  return undefined;
}

// R-42: a table caption is a paragraph sibling whose pPr carries the
// Caption style (same marker image setCaption writes and the HTML exporter
// reads at export/html.ts:707-709). Both 'w:val' and bare 'val' spellings
// count, mirroring the image caption check.
function isCaptionParagraphNode(n: Node | undefined): boolean {
  if (!n || n.type !== 'paragraph' || !n.xml) return false;
  const pPr = (n.xml as Element).getElementsByTagName('w:pPr')[0] as Element | undefined;
  const pStyle = pPr?.getElementsByTagName('w:pStyle')[0] as Element | undefined;
  const v = pStyle?.getAttribute('w:val') ?? pStyle?.getAttribute('val');
  return v === 'Caption';
}

// Zebra striping is not a table property: setShading paints alternate data rows cell by cell
// (odd rows one fill, even rows another). A cloned row therefore carries its source row's fill
// and breaks the pattern, so addRow re-applies it, but only when the table really is striped.

/** The one fill shared by every cell of a row, or null when cells differ or any is unshaded. */
function uniformRowFill(tr: Element): string | null {
  const cells = rowCells(tr);
  if (cells.length === 0) return null;
  let fill: string | null = null;
  for (const tc of cells) {
    const shd = directChildren(directChildren(tc, 'w:tcPr')[0] ?? tc, 'w:shd')[0];
    const value = shd?.getAttribute('w:fill');
    if (!value || value === 'auto') return null;
    if (fill !== null && fill !== value) return null;
    fill = value;
  }
  return fill;
}

/** The two alternating fills of a striped table (odd data rows, even data rows), or null. */
function detectZebra(rows: Element[]): { odd: string; even: string } | null {
  let odd: string | null = null;
  let even: string | null = null;
  const body = rows.slice(1);
  if (body.length < 2) return null;
  for (let i = 0; i < body.length; i++) {
    const fill = uniformRowFill(body[i]);
    if (fill === null) return null;
    if (i % 2 === 0) {
      if (odd !== null && odd !== fill) return null;
      odd = fill;
    } else {
      if (even !== null && even !== fill) return null;
      even = fill;
    }
  }
  return odd !== null && even !== null && odd !== even ? { odd, even } : null;
}

function paintRowFill(tr: Element, fill: string): void {
  for (const tc of rowCells(tr)) {
    const doc = tc.ownerDocument;
    if (!doc) continue;
    let tcPr = directChildren(tc, 'w:tcPr')[0];
    if (!tcPr) {
      tcPr = createWordElement(doc, 'w:tcPr');
      tc.insertBefore(tcPr, tc.firstChild);
    }
    let shd = directChildren(tcPr, 'w:shd')[0];
    if (!shd) {
      shd = createWordElement(doc, 'w:shd');
      tcPr.appendChild(shd);
    }
    shd.setAttribute('w:val', 'clear');
    shd.setAttribute('w:color', 'auto');
    shd.setAttribute('w:fill', fill);
    sortChildrenBySchema(tcPr, TCPR_CHILD_ORDER);
  }
}

/** Paint every data row by its position so the rows below an insert or a removal continue the pattern. */
function restripe(tblEl: Element, zebra: { odd: string; even: string }): void {
  tableRows(tblEl).slice(1).forEach((tr, i) => paintRowFill(tr, i % 2 === 0 ? zebra.odd : zebra.even));
}

// Rows and columns are numbered from 1 in the operation, as Word, Excel and the inspect grid
// (r1c1) number them. The code below indexes arrays, so every such number is shifted down once
// here, flat and inside params; messages add the 1 back before they print a number.
const GRID_NUMBER_FIELDS = [
  'rowIndex', 'row', 'colIndex', 'col', 'columnIndex', 'index', 'afterIndex', 'fromRow', 'fromCol', 'toRow', 'toCol',
] as const;

function shiftGridNumbers(source: Record<string, unknown>): Record<string, unknown> {
  let shifted: Record<string, unknown> | undefined;
  for (const key of GRID_NUMBER_FIELDS) {
    const v = source[key];
    const whole =
      (typeof v === 'number' && Number.isInteger(v)) || (typeof v === 'string' && /^\s*-?\d+\s*$/.test(v));
    if (!whole) continue;
    shifted ??= { ...source };
    shifted[key] = Number(v) - 1;
  }
  return shifted ?? source;
}

/** A row or column number as the caller wrote it: whole numbers were shifted on the way in, anything else was not. */
const shown = (n: number): number => (Number.isInteger(n) ? n + 1 : n);

/** Refuse a row number (already shifted to 0-based) that is not one of the table's rows. */
function assertRowInRange(opName: string, param: string, zeroBased: number, rowCount: number): void {
  if (!Number.isInteger(zeroBased) || zeroBased < 0 || zeroBased >= rowCount) {
    throw new Error(
      `E_VALIDATION: ${opName} row index ${shown(zeroBased)} out of bounds (table has ${rowCount} rows). Remedy: pass ${param} in [${opName === 'addRow' ? '0' : '1'}, ${rowCount}], counting from 1${opName === 'addRow' ? '; 0 puts the row above the first' : ''}.`
    );
  }
}

/** Refuse a column number (already shifted to 0-based) that is not one of the table's columns; `within` finishes "(...)" in the message. */
function assertColumnInRange(opName: string, param: string, zeroBased: number, columnCount: number, within: string): void {
  if (!Number.isInteger(zeroBased) || zeroBased < 0 || zeroBased >= columnCount) {
    throw new Error(
      `E_VALIDATION: ${opName} column index ${shown(zeroBased)} out of bounds (${within}). Remedy: pass ${param} in [1, ${columnCount}], counting from 1.`
    );
  }
}

/** The widest row, counting the columns a merge covers. */
function shiftTableGridNumbers(op: TableOperation): TableOperation {
  const flat = shiftGridNumbers(op as unknown as Record<string, unknown>);
  const params = typeof op.params === 'object' && op.params !== null ? shiftGridNumbers(op.params as Record<string, unknown>) : op.params;
  if (flat === (op as unknown) && params === op.params) return op;
  return { ...flat, params } as unknown as TableOperation;
}

/** The operations that change how cells look, which also take a row, a column or a block of cells. */
const CELL_LOOK_OPERATIONS = ['setCellShading', 'setCellTextColor', 'setCellAlignment', 'setVerticalAlign'];

/** Runs a cell operation on each cell of a range named in the target, or returns null when the operation names no range. */
function executeOnRange(opIn: TableOperation, ast: DocumentAST, guide?: StyleGuideConfig, parser?: DocxParser): TableOperationResult | null {
  const given = opIn as unknown as Record<string, unknown>;
  const params = (opIn.params ?? {}) as Record<string, unknown>;
  const target = given.target ?? given.tableId ?? params.target ?? params.tableId;
  const operation = String(params.op ?? given.op ?? given.operation ?? params.operation ?? '');
  const row = rowIndexAlias(params, opIn);
  const column = colIndexAlias(params, opIn);
  let range = parseCellRange(target);
  const match = params.match ?? given.match;
  const single = (row === undefined) !== (column === undefined);
  if (range && (row !== undefined || column !== undefined)) {
    throw toError('E_VALIDATION', `the target ${String(target)} names its cells, so rowIndex and colIndex say a second thing.`, 'Leave rowIndex and colIndex out, or target the table by its id.');
  }
  // Shading names one cell by row and column; with only one of them it means the whole row or column. `match` picks among the
  // cells that the target, the row or the column name, or among all of the table.
  if (!range && typeof target === 'string' && (match !== undefined ? CELL_LOOK_OPERATIONS.includes(operation) : operation === 'setCellShading' && single)) {
    if (row !== undefined && column !== undefined) range = parseCellRange(`${target}:r${Number(row)}c${Number(column)}-r${Number(row)}c${Number(column)}`);
    else if (row !== undefined) range = parseCellRange(`${target}:r${Number(row)}`);
    else if (column !== undefined) range = parseCellRange(`${target}:c${Number(column)}`);
    else range = { tableId: target, top: 1, left: 1, bottom: Infinity, right: Infinity };
  }
  if (!range) return null;
  if (!CELL_LOOK_OPERATIONS.includes(operation)) {
    throw toError('E_VALIDATION', `table ${operation} does not take a row, column or block of cells as its target.`, `Target the table by its id. A range works with ${CELL_LOOK_OPERATIONS.join(', ')} and the style operation.`);
  }
  const table = findNode(ast, range.tableId);
  if (!table || (table.xml as Element | undefined)?.tagName !== 'w:tbl') throw new Error(`Table target '${range.tableId}' not found.`);
  const warnings = new Set<string>();
  const revisionIds: number[] = [];
  const rest = Object.fromEntries(Object.entries(params).filter(([key]) => !['rowIndex', 'row', 'colIndex', 'col', 'columnIndex', 'target', 'tableId', 'match', 'matchCase', 'regex'].includes(key)));
  let cells = cellsInRange(table.xml as Element, range, String(target));
  if (match !== undefined) {
    const matchCase = (params.matchCase ?? given.matchCase) !== false;
    const regex = (params.regex ?? given.regex) === true;
    cells = cells.filter((cell) => findMatchSpans(blockText(cell.tc), String(match), matchCase, false, regex).length > 0);
    if (cells.length === 0) throw toError('E_NOT_FOUND', `text "${String(match)}" not found in any of those cells of ${range.tableId}.`, 'Read the table with inspect, then pass text that a cell holds.');
  }
  for (const cell of cells) {
    const one = { ...given, target: range.tableId, tableId: undefined, rowIndex: cell.row, colIndex: cell.col, row: undefined, col: undefined, columnIndex: undefined, match: undefined, matchCase: undefined, regex: undefined, params: opIn.params ? rest : undefined };
    const result = executeTable(one as unknown as TableOperation, ast, guide, parser);
    for (const warning of result.warnings) warnings.add(warning);
    revisionIds.push(...(result.revisionIds ?? []));
  }
  return { warnings: [...warnings], ...(revisionIds.length ? { revisionIds } : {}) };
}

/** The message for a table id that is not there, with the parameters of the operation the caller asked for. */
function tableNotFound(target: string, available: string[], operation: string): string {
  const reads = (TABLE_SUBOP_KEYS[operation] ?? []).filter((key) => !['rowIndex', 'colIndex', 'columnIndex'].includes(key));
  return (
    `Table target '${target}' not found. Available table nodes: ${available.join(', ') || 'none'}. ` +
    `Expected shape: { action:'table', target:'<tableId>', operation:'${operation || 'updateCell'}' }${reads.length > 0 ? `, which also reads ${reads.join(', ')}` : ''}`
  );
}

export function executeTable(opIn: TableOperation, ast: DocumentAST, guide?: StyleGuideConfig, parser?: DocxParser): TableOperationResult {
  const ranged = executeOnRange(opIn, ast, guide, parser);
  if (ranged) return ranged;
  const op = shiftTableGridNumbers(opIn);
  const targetId = op.target || op.tableId || ((typeof op.params === 'object' && op.params !== null) ? ((op.params as Record<string, unknown>).target as string | undefined || (op.params as Record<string, unknown>).tableId as string | undefined) : undefined) || '';
  const raw = (op.params || {}) as Record<string, unknown>;
  const rawOp = raw.op ?? op.op ?? op.operation ?? op.params?.operation ?? '';
  const resolvedOp = String(rawOp);

  let tableNode: Node | null = null;
  if (targetId) {
    for (const section of ast.sections) {
      const found = section.nodes.find(n =>
        n.id === targetId ||
        ((n.xml as Element | undefined)?.getAttribute?.('data-astra-id') === targetId)
      );
      if (found) {
        tableNode = found;
        break;
      }
    }
    if (!tableNode) {
      const available = ast.sections.flatMap(s => s.nodes.filter(n => n.type === 'table').map(n => n.id));
      throw new Error(tableNotFound(targetId, available, resolvedOp));
    }
  } else {
    // If targetId is not specified, try to find the first table node
    for (const section of ast.sections) {
      const found = section.nodes.find(n => n.type === 'table');
      if (found) {
        tableNode = found;
        break;
      }
    }
  }

  if (!tableNode || !tableNode.xml) {
    if (resolvedOp === 'setTableAlignment' && !targetId) {
      throw toError(
        'E_VALIDATION',
        'Table operation "setTableAlignment" requires a target table node id.',
        'Pass target: "<tableNodeId>" in the operation payload.'
      );
    }
    const available = ast.sections.flatMap(s => s.nodes.filter(n => n.type === 'table').map(n => n.id));
    throw new Error(tableNotFound(targetId || '(missing)', available, resolvedOp));
  }

  if (tableNode.type !== 'table' || (tableNode.xml as Element)?.localName !== 'tbl') {
    const available = ast.sections.flatMap(s => s.nodes.filter(n => n.type === 'table').map(n => n.id));
    throw toError(
      'E_VALIDATION',
      `Target '${targetId}' is a ${tableNode.type} (<${(tableNode.xml as Element)?.localName || tableNode.type}>), but table operations require a table target.`,
      `Pass a valid table target id (${available.length > 0 ? `e.g. ${available.join(', ')}` : 'inspect document for table nodes'}) from inspect_document.`
    );
  }

  validateVersion(tableNode, op.expectedVersion);

  const tblEl: Element = tableNode.xml;
  // Resolve rows from DIRECT children only: getElementsByTagName would also
  // return rows of nested tables and silently shift every row index.
  const rows = tableRows(tblEl);

  // Accept params either nested under params:{} or flat on the operation
  const pick = <T>(key: string, flat: T | undefined): T | undefined =>
    raw[key] !== undefined ? (raw[key] as T) : (op[key] !== undefined ? (op[key] as T) : flat);

  const rawCells = pick('cells', op.cells);
  const cellsArray = Array.isArray(rawCells)
    ? (rawCells as unknown[]).map(v => String(v ?? ''))
    : undefined;

  const P = {
    op: resolvedOp,
    rowIndex: Number(rowIndexAlias(raw, op) ?? 0),
    // Alias order (see helpers): colIndex > col > columnIndex, nested params > flat.
    colIndex: Number(colIndexAlias(raw, op) ?? 0),
    text: String(pick('text', op.text) ?? ''),
    afterIndex: Number(pick('afterIndex', op.afterIndex) ?? rows.length - 1),
    cells: cellsArray,
    index: Number(pick('index', op.index) ?? 0),
    fill: String(resolveColourInput(pick('fill', op.fill) ?? 'F7F9FC')).replace(/^#/, ''),
    headerFill: (resolveColourInput(pick('headerFill', op.headerFill)) as string | undefined)?.replace(/^#/, ''),
    zebra: pick('zebra', op.zebra) as boolean | undefined,
    // Explicit header/single-cell text color for setShading/setCellShading
    // (flat or nested in params; wins over the guide per the precedence
    // invariant). Validated below before any mutation.
    textColor: resolveColourInput(pick('textColor', op.textColor)) as string | undefined,
  };

  // Advisory warnings collected across shading ops (contrast guardrail).
  // Returned to the caller in the typed result; never a failure.
  const warnings: string[] = [];
  const revisionIds: number[] = [];
  let notTracked: string | undefined;
  const warnedContrastPairs = new Set<string>();

  // Explicit text color for the shading ops (validated up-front so a bad
  // value fails closed before any mutation). Applies to the header row for
  // setShading and to the single cell for setCellShading; wins over the
  // guide per the precedence invariant (explicit > guide > built-in).
  let explicitTextColor: string | undefined;
  if ((resolvedOp === 'setShading' || resolvedOp === 'setCellShading') && P.textColor !== undefined) {
    const normText = String(P.textColor).replace(/^#/, '');
    if (!/^[0-9A-Fa-f]{6}$/.test(normText)) {
      throw new Error(
        `E_VALIDATION: ${resolvedOp} requires textColor as ${colourForms()} (got textColor='${String(P.textColor)}'). ` +
          `Remedy: pass textColor as 6 hex digits, e.g. textColor:'FFFFFF', or a colour name such as 'white'.`
      );
    }
    explicitTextColor = normText.toUpperCase();
  }

  /**
   * Guide default for a freshly shaded fill: the guide header text when the
   * fill is too dark for default dark text (WCAG AA 4.5:1, computed — never
   * string-matched against headerFill, so light fills stay dark-texted even
   * under a dark-header guide). Undefined without a guide, without a guide
   * header text, or when the fill already contrasts with dark text.
   */
  const guideTextForFill = (normFill: string): string | undefined => {
    const headerText = guide?.tables?.headerText?.replace(/^#/, '').toUpperCase();
    if (!headerText || !/^[0-9A-F]{6}$/.test(headerText)) return undefined;
    if (!/^[0-9A-Fa-f]{6}$/.test(normFill)) return undefined;
    return headerTextChoice(normFill, headerText).text;
  };

  // Row edits follow the document's Track Changes setting; an explicit trackChanges on the operation wins.
  const rowTracking = (): boolean => (op.trackChanges ?? raw.trackChanges ?? ast.settings.trackChanges) === true;
  const rowContext = () => {
    const stamp = resolveRevisionStamp(pick('author', op.author), pick('date', op.date), ast.settings.defaultAuthor);
    return { author: stamp.author, date: stamp.date, next: () => takeRevisionId(ast) };
  };

  switch (P.op) {
    case 'updateCell': {
      const { rowIndex, colIndex, text } = P;
      const takeId = (): number => { const id = takeRevisionId(ast); revisionIds.push(id); return id; };
      // Who and when for a tracked cell edit: this call's author/date, else the document default.
      const stamp = resolveRevisionStamp(pick('author', op.author), pick('date', op.date), ast.settings.defaultAuthor);
      const trackChanges = op.trackChanges ?? raw.trackChanges ?? ast.settings.trackChanges;
      const trackOn = trackChanges === true;
      if (!Number.isInteger(rowIndex) || rowIndex < 0) {
        throw new Error(
          `E_VALIDATION: updateCell row index ${shown(rowIndex)} out of bounds (table has ${rows.length} rows). Remedy: pass rowIndex in [1, ${rows.length}], counting from 1.`
        );
      }
      if (!Number.isInteger(colIndex) || colIndex < 0) {
        throw new Error(
          `E_VALIDATION: updateCell column index ${shown(colIndex)} out of bounds. Remedy: pass colIndex >= 1 (columns are numbered from 1).`
        );
      }
      const tr = rows[rowIndex];
      if (!tr) {
        throw new Error(
          `E_VALIDATION: updateCell row index ${shown(rowIndex)} out of bounds (table has ${rows.length} rows). Remedy: pass rowIndex in [1, ${rows.length}], counting from 1.`
        );
      }
      const tc = resolveTableCell(tr, colIndex, 'updateCell');
      // Only this cell's own paragraphs count — never a nested table's. A tracked edit is recorded on the text;
      // w:cellIns and w:cellDel are for cells that are added or removed.
      const fields = pick('removeFields', op.removeFields) === true ? 'replace' as const : undefined;
      const revisionIdsOfCell = setCellText(tc, text, { tracked: trackOn, fields, ...stamp, nextId: takeId }, { ast, parser });
      if (trackOn && revisionIdsOfCell.length) tableNode.metadata.hasTrackedChanges = true;
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'setCaption': {
      // R-42: table caption with placement ('above' default | 'below').
      // Creates (or adopts + moves) a Caption-styled paragraph sibling on
      // the requested side of the table, in DOM order AND AST order, so
      // every exporter serializes it on that side with no exporter change:
      // document.xml carries the caption paragraph before/after the w:tbl,
      // and HTML/Markdown render the sibling paragraph in node order.
      // The caption text lives ONLY in the sibling (never copied into
      // metadata.caption) so HTML/Markdown render it exactly once.
      // Where it stands in the document says on which side of the table it is.
      const captionRaw = raw.captionText ?? op.captionText;
      if (captionRaw === undefined || captionRaw === null || String(captionRaw).trim() === '') {
        throw new Error(
          `E_VALIDATION: setCaption requires captionText (got ${captionRaw === undefined ? 'no captionText' : "'" + String(captionRaw) + "'"}). ` +
            `Remedy: pass captionText as a non-empty string (e.g. { action:'table', target:'<tableId>', operation:'setCaption', captionText:'Table 1: Results' }); run \`astra inspect\` to list table ids.`
        );
      }
      const captionText = String(captionRaw);
      const posRaw = raw.captionPosition ?? op.captionPosition ?? 'above';
      const captionPosition = String(posRaw);
      if (captionPosition !== 'above' && captionPosition !== 'below') {
        throw new Error(
          `E_VALIDATION: setCaption captionPosition must be 'above'|'below' (got '${String(posRaw)}'). ` +
            `Remedy: pass captionPosition:'above' (default) or captionPosition:'below'; run \`astra inspect\` to list table ids.`
        );
      }
      let capSection: { nodes: Node[] } | null = null;
      for (const section of ast.sections) {
        if (section.nodes.some(n => n.id === tableNode.id)) {
          capSection = section;
          break;
        }
      }
      if (!capSection) {
        throw new Error(
          `E_VALIDATION: setCaption target table '${tableNode.id}' is detached from the AST. ` +
            `Remedy: re-read ids via \`astra inspect\` and retry.`
        );
      }
      const parent = tblEl.parentNode as Element | null;
      if (!parent) {
        throw new Error(
          `E_VALIDATION: setCaption target table '${tableNode.id}' is detached from the XML DOM parent. ` +
            `Remedy: re-read ids via \`astra inspect\` and retry.`
        );
      }
      const doc = tblEl.ownerDocument;
      const wantBefore = captionPosition === 'above';
      const tableIdxNow = capSection.nodes.findIndex(n => n.id === tableNode.id);
      const beforeNode = tableIdxNow > 0 ? capSection.nodes[tableIdxNow - 1] : undefined;
      const afterNode = tableIdxNow + 1 < capSection.nodes.length ? capSection.nodes[tableIdxNow + 1] : undefined;
      // Adopt the requested-side caption when present (idempotent re-set),
      // else move the opposite-side one, else mint a fresh paragraph.
      // This op never creates a second caption and never deletes one.
      let capNode: Node | undefined;
      // A picture's caption beside the table stays the picture's.
      const ofTable = (node: Node | undefined): boolean => isCaptionParagraphNode(node) && (captionKindOf(node!.xml as Element) !== 'fig' || /^\s*(figure|fig\.)/i.test(captionText));
      if (wantBefore && ofTable(beforeNode)) capNode = beforeNode;
      else if (!wantBefore && ofTable(afterNode)) capNode = afterNode;
      else if (wantBefore && ofTable(afterNode)) capNode = afterNode;
      else if (!wantBefore && ofTable(beforeNode)) capNode = beforeNode;
      if (!capNode) {
        const liveIds = new Set<string>();
        for (const s of ast.sections) for (const n of s.nodes) liveIds.add(n.id);
        // Deterministic by default (content-seeded hash, same pattern as
        // callout/section); wall-clock only on explicit/env opt-out.
        let capId: string;
        if (isTableReproducible()) {
          const base = `tcap_${tableNode.id}_${tableCaptionHash8(`${tableNode.id}:${captionText}:${captionPosition}`)}`;
          capId = base;
          let n = 2;
          while (liveIds.has(capId)) capId = `${base}_${n++}`;
        } else {
          capId = `tcap_${tableNode.id}_${Date.now()}`;
          let seq = 0;
          while (liveIds.has(capId)) capId = `tcap_${tableNode.id}_${Date.now()}_${++seq}`;
        }
        const p = createWordElement(doc, 'w:p');
        p.setAttribute('data-astra-id', capId);
        const pPr = createWordElement(doc, 'w:pPr');
        const pStyle = createWordElement(doc, 'w:pStyle');
        pStyle.setAttribute('w:val', 'Caption');
        pPr.appendChild(pStyle);
        p.appendChild(pPr);
        capNode = {
          id: capId,
          type: 'paragraph',
          xml: p,
          metadata: {
            text: captionText,
            namedStyle: 'Caption',
            hasCitation: false,
            hasComment: false,
            hasBookmark: false,
            hasTrackedChanges: false,
            hasEquation: false,
            hasField: false,
            hasImage: false,
            hasHyperlink: false,
          },
          version: 1,
          checksum: '',
        };
      }
      // Only what differs changes, so a numbering field or a bookmark in the caption stays where it is.
      const capEl = capNode.xml as Element;
      const fresh = !capEl.parentNode;
      const sideBefore = capEl.parentNode ? (capEl.nextSibling === tblEl || capSection.nodes.findIndex((n) => n.id === capNode!.id) < capSection.nodes.findIndex((n) => n.id === tableNode.id)) : wantBefore;
      const trackedCaption = rowTracking();
      const capCtx = trackedCaption ? rowContext() : null;
      // A new caption, or one whose formulas and marks are to show, is written as a table cell is.
      let ids: number[] = [];
      if (fresh) writeMarkedCaption(capEl, captionText, ast, parser);
      else if (captionIsRewritten(capEl, captionText)) ids = writeMarkedCaption(capEl, captionText, ast, parser, capCtx ?? undefined);
      else ids = writeParagraphText(capEl, captionText, {
        tracked: trackedCaption, author: capCtx?.author ?? '', date: capCtx?.date ?? '', nextId: () => takeRevisionId(ast),
        fields: pick('removeFields', op.removeFields) === true ? 'replace' : undefined,
      });
      // A caption below its table does not drag along what follows.
      if (!wantBefore) keepWithNext(capEl, false);
      if (trackedCaption && capCtx) {
        if (!fresh) revisionIds.push(...ids);
        if (!fresh && sideBefore !== wantBefore) notTracked = 'ASTra does not record the move of a caption to the other side of the table as a tracked change';
        tableNode.metadata.hasTrackedChanges = true;
      }
      // Reposition in DOM + AST (remove-then-insert converges moves and
      // fresh nodes through one path).
      if (capEl.parentNode) capEl.parentNode.removeChild(capEl);
      const staleIdx = capSection.nodes.findIndex(n => n.id === capNode!.id);
      if (staleIdx !== -1) capSection.nodes.splice(staleIdx, 1);
      const tIdx = capSection.nodes.findIndex(n => n.id === tableNode.id);
      if (wantBefore) {
        parent.insertBefore(capEl, tblEl);
        capSection.nodes.splice(tIdx, 0, capNode);
      } else {
        parent.insertBefore(capEl, tblEl.nextSibling);
        capSection.nodes.splice(tIdx + 1, 0, capNode);
      }
      if (fresh) parser?.registerBlock(capNode.id, capEl);
      capNode.metadata.text = textWithMath(capEl);
      capNode.metadata.namedStyle = 'Caption';
      capNode.version += 1;
      capNode.checksum = calculateNodeChecksumSync(new XMLSerializer().serializeToString(capEl));
      tableNode.version += 1;
      const label = pick('label', op.label);
      // A caption that calls itself a figure, as over pictures laid out side by side, is counted with the figures.
      const kind = /^\s*(figure|fig\.)/i.test(captionText) ? 'fig' : 'tab';
      const startAt = pick('startAt', op.startAt) as number | undefined;
      assertNumbered(label, startAt);
      if (label !== undefined && parser) revisionIds.push(...numberCaption(capNode, kind, String(label), ast, parser, fresh ? undefined : capCtx ?? undefined, (text) => warnings.push(text), startAt));
      // A new caption is an inserted paragraph, its number with it, so it is marked once it is whole.
      if (fresh && capCtx) {
        revisionIds.push(...trackInsertedBlock(capEl, capCtx));
        capNode.checksum = calculateNodeChecksumSync(new XMLSerializer().serializeToString(capEl));
      }
      break;
    }
    case 'addRow': {
      const { afterIndex } = P;
      // afterIndex 0 (shifted to -1 here): the row goes above the first and takes its format.
      const first = pick('afterIndex', op.afterIndex) !== undefined && afterIndex === -1;
      if (!first && pick('afterIndex', op.afterIndex) !== undefined) assertRowInRange('addRow', 'afterIndex', afterIndex, rows.length);
      const refRow = first ? rows[0]! : rows[afterIndex] || rows[rows.length - 1];
      // A value with no cell to hold it would be dropped without a word.
      const width = rowCells(refRow).length;
      if (Array.isArray(P.cells) && P.cells.length > width) {
        throw Object.assign(new Error(`E_VALIDATION: addRow has ${P.cells.length} cells, but the row it copies has ${width}.`), {
          code: 'E_VALIDATION',
          remedy: `Pass at most ${width} cells; a merged cell counts once.`,
        });
      }
      const newRow = rowLike(refRow, Array.isArray(P.cells) ? P.cells : [], { ast, parser });
      {
        // A vertical merge goes on through the new row only where the row below belongs to it; at the bottom of the
        // merge, or beside it, the new cell is a plain cell (Word does the same).
        const grid = readTableGrid(tblEl);
        const refIndex = rows.indexOf(refRow);
        const refCells = grid.rows[refIndex]?.cells ?? [];
        const below = grid.rows[refIndex + 1];
        rowCells(newRow).forEach((tc, i) => {
          const source = refCells[i];
          if (!source) return;
          const under = below ? cellCovering(below, source.col) : undefined;
          const continues = !first && under?.vMerge === 'continue';
          const given = Array.isArray(P.cells) ? P.cells[i] : undefined;
          if (continues && given !== undefined && given !== null && String(given) !== '') {
            throw new Error(
              `E_VALIDATION: addRow cells[${i}] would sit inside a merged cell (grid column ${source.col + 1}), where text is hidden. ` +
                `Remedy: leave that entry empty, or add the row after the merged cell ends.`
            );
          }
          setCellLayout(tc, { vMerge: continues ? 'continue' : null });
        });
      }
      // B-6 pagination hygiene: a new data row keeps cantSplit but must
      // never inherit tblHeader (only the true header row repeats). A row above the first keeps it: repeated header rows start at the top.
      let newTrPr = directChildren(newRow, 'w:trPr')[0];
      if (!newTrPr) {
        newTrPr = createWordElement(tblEl.ownerDocument, 'w:trPr');
        newRow.insertBefore(newTrPr, newRow.firstChild);
      }
      const staleHeader = newTrPr.getElementsByTagName('w:tblHeader')[0];
      if (staleHeader && !first) newTrPr.removeChild(staleHeader);
      if (!newTrPr.getElementsByTagName('w:cantSplit')[0]) {
        newTrPr.appendChild(createWordElement(tblEl.ownerDocument, 'w:cantSplit'));
        sortChildrenBySchema(newTrPr, TRPR_CHILD_ORDER);
      }
      const zebra = detectZebra(rows);
      // The new row goes beside the row it is added after, so a row inside a content control gets its neighbour there.
      (refRow.parentNode as Element).insertBefore(newRow, first ? refRow : refRow.nextSibling);
      if (zebra) restripe(tblEl, zebra);
      if (rowTracking()) {
        // Word marks a new row as an inserted row with its content inserted.
        revisionIds.push(...trackInsertedRow(newRow, rowContext()));
        tableNode.metadata.hasTrackedChanges = true;
      }
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'deleteRow': {
      // Precedence: index > rowIndex > row (nested params win over flat within
      // the same name; row aliases per rowIndexAlias). No default: a missing
      // index must never delete the header row.
      const indexSrc = raw.index ?? op.index ?? rowIndexAlias(raw, op);
      if (indexSrc === undefined) {
        throw new Error(
          `E_VALIDATION: deleteRow requires a row index (table has ${rows.length} rows). Remedy: pass index (or rowIndex) in [1, ${rows.length}], counting from 1.`
        );
      }
      const index = typeof indexSrc === 'number' || (typeof indexSrc === 'string' && indexSrc.trim() !== '') ? Number(indexSrc) : NaN;
      if (!Number.isInteger(index) || index < 0 || !rows[index]) {
        throw new Error(
          `E_VALIDATION: deleteRow row index ${shown(index)} out of bounds (table has ${rows.length} rows). Remedy: pass index in [1, ${rows.length}], counting from 1.`
        );
      }
      // Stripes are painted cell by cell, so removing a body row leaves the rows below it one fill out of step.
      const zebra = index > 0 ? detectZebra(rows) : null;
      if (rowTracking()) {
        const row = rows[index];
        const ctx = rowContext();
        const mark = (name: string): Element | undefined => {
          const trPr = directChildren(row, 'w:trPr')[0];
          return trPr ? directChildren(trPr, name)[0] : undefined;
        };
        const authorOf = (el: Element | undefined): string => el?.getAttribute('w:author') ?? '';
        if (mark('w:del')) {
          throw new Error(`E_VALIDATION: deleteRow row ${index + 1} is already deleted by a tracked change. Remedy: accept or reject that change first.`);
        }
        if (mark('w:ins') && authorOf(mark('w:ins')) === ctx.author) {
          // A row this author added and now deletes was never anyone else's: it goes without a trace, as in Word.
          deleteTableRow(tblEl, index);
        } else {
          // The row below takes over a vertical merge this row starts when the deletion is accepted, and with it the
          // text of the merged cell, which is added there as a tracked insertion.
          const grid = readTableGrid(tblEl);
          const next = grid.rows[index + 1];
          for (const cell of grid.rows[index]?.cells ?? []) {
            if (cell.vMerge !== 'restart' || !next) continue;
            const below = cellCovering(next, cell.col);
            if (!below || below.vMerge !== 'continue') continue;
            const blocks = directChildren(cell.tc, 'w:p');
            const filled = blocks.some((p) => (p.textContent ?? '').length > 0 || p.getElementsByTagName('w:drawing').length > 0);
            if (!filled) continue;
            if (directChildren(cell.tc, 'w:tbl').length || directChildren(below.tc, 'w:p').length !== 1 || (directChildren(below.tc, 'w:p')[0].textContent ?? '').length > 0) {
              throw new Error(
                `E_VALIDATION: deleteRow row ${index + 1} starts a vertically merged cell that holds a nested table, or the merge continues into a cell that is not empty; a tracked delete cannot carry that content down. ` +
                  `Remedy: re-run with trackChanges:false, or unmerge the cell first.`
              );
            }
            const target = directChildren(below.tc, 'w:p')[0];
            blocks.forEach((source, i) => {
              const copy = source.cloneNode(true) as Element;
              for (const attr of Array.from(copy.attributes)) if (/paraId|textId/.test(attr.name)) copy.removeAttribute(attr.name);
              renumberRevisions(copy, ctx);
              if (i < blocks.length - 1) {
                below.tc.insertBefore(copy, target);
                revisionIds.push(...trackInsertedBlock(copy, ctx));
              } else {
                const pPr = directChildren(copy, 'w:pPr')[0];
                if (pPr) {
                  const old = directChildren(target, 'w:pPr')[0];
                  if (old) target.removeChild(old);
                  target.insertBefore(pPr, target.firstChild);
                }
                const runs = Array.from(copy.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).localName !== 'pPr');
                for (const run of runs) target.appendChild(run);
                revisionIds.push(...trackInsertedRuns(runs, ctx));
              }
            });
          }
          // Word marks a deleted row as a deleted row with its content deleted; rejecting brings it back whole.
          revisionIds.push(...trackDeletedRow(row, ctx));
          tableNode.metadata.hasTrackedChanges = true;
        }
      } else {
        deleteTableRow(tblEl, index);
        if (zebra) restripe(tblEl, zebra);
      }
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'setShading': {
      const fill = P.fill;
      const isZebra = P.zebra !== false;
      rows.forEach((row, rIdx) => {
        const rowFill = rIdx === 0
          ? (P.headerFill || fill)
          : (isZebra ? (rIdx % 2 === 1 ? fill : 'FFFFFF') : fill);
        if (isZebra && rIdx === 0 && !P.headerFill) return;
        const cells = rowCells(row);
        cells.forEach((tc, cIdx) => {
          let tcPr = directChildren(tc, 'w:tcPr')[0];
          if (!tcPr) {
            tcPr = createWordElement(tblEl.ownerDocument, 'w:tcPr');
            tc.insertBefore(tcPr, tc.firstChild);
          }
          let shd = tcPr.getElementsByTagName('w:shd')[0];
          if (!shd) {
            shd = createWordElement(tblEl.ownerDocument, 'w:shd');
            tcPr.appendChild(shd);
          }
          shd.setAttribute('w:val', 'clear');
          shd.setAttribute('w:color', 'auto');
          shd.setAttribute('w:fill', rowFill);
          sortChildrenBySchema(tcPr, TCPR_CHILD_ORDER);
          // Header row taste defaulting (explicit > guide > built-in): an
          // explicit textColor always wins; otherwise the guide header text
          // applies when the fresh fill is too dark for dark text (WCAG-gated,
          // computed per fill). Body rows keep their existing text.
          let effectiveText: string | undefined;
          if (rIdx === 0) {
            effectiveText = explicitTextColor ?? guideTextForFill(rowFill);
            if (effectiveText === undefined) {
              // No explicit colour and no guide colour: pick white or black by contrast, so a dark
              // header fill does not leave unreadable black text.
              const auto = autoTextForFill(rowFill, firstExplicitCellTextColor(tc));
              if (auto) {
                effectiveText = auto;
                noteAutoText(warnings, warnedContrastPairs, rowFill, auto, `header cell (${rIdx + 1},${cIdx + 1}) of table '${tableNode.id}'`);
              }
            }
            if (effectiveText && tblEl.ownerDocument) {
              paintCellTextColor(tc, tblEl.ownerDocument, effectiveText);
            }
          }
          // Contrast guardrail: advisory only, never fails the op.
          warnIfLowContrast(warnings, warnedContrastPairs, rowFill, effectiveText ?? firstExplicitCellTextColor(tc) ?? '000000', `cell (${rIdx + 1},${cIdx + 1}) of table '${tableNode.id}'`);
        });
      });
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'setColumnWidths': {
      let widths = (raw.widths || op.widths || raw.columnWidths || op.columnWidths || op.params?.widths || op.params?.columnWidths) as unknown;
      if (Array.isArray(widths) && widths.some((w) => typeof w === 'string' && w.trim().endsWith('%'))) {
        // Shares of the table as it is, or of the text width for a table that states no grid.
        const grid = Array.from(tblEl.getElementsByTagName('w:tblGrid')[0]?.getElementsByTagName('w:gridCol') ?? []).reduce((sum, col) => sum + (Number(col.getAttribute('w:w')) || 0), 0);
        widths = sharesToTwips(widths as unknown[], grid || textWidthTwipsOf(ast.sections.find((section) => section.nodes.includes(tableNode as Node))?.pageSetup), 'setColumnWidths widths');
      }
      if (!Array.isArray(widths) || widths.length === 0) {
        throw new Error(
          `E_VALIDATION: setColumnWidths requires an array of widths in DXA (e.g. widths: [2000, 3000, 3000]) (got ${Array.isArray(widths) ? 'empty array' : typeof widths}). ` +
            `Remedy: pass widths (or columnWidths) as a non-empty array of positive integer twips, e.g. widths:[2000, 3000, 3000].`
        );
      }
      widths.forEach((w: unknown, i: number) => {
        if (typeof w !== 'number' || !Number.isInteger(w) || (w as number) <= 0) {
          throw new Error(
            `E_VALIDATION: setColumnWidths widths[${i}] must be a positive integer in DXA (got ${String(w)}). ` +
              `Remedy: pass widths as positive integer twips, e.g. widths:[2000, 3000, 3000].`
          );
        }
      });
      // One width per grid column; a merged cell takes the sum of the columns it covers.
      setGridColumnWidths(tblEl, widths as number[]);
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'setColumnWidth': {
      // Precedence per colIndexAlias: colIndex > col > columnIndex. The column is a grid column; every cell over it,
      // merged or not, takes the new width.
      const colIdx = Number(colIndexAlias(raw, op) ?? P.colIndex ?? 0);
      const width = Number(raw.width ?? op.width ?? raw.w ?? op.w ?? 2000);
      if (!Number.isFinite(width)) {
        throw toError('E_VALIDATION', `setColumnWidth width must be twips (got ${JSON.stringify(raw.width ?? op.width)})`, 'give one column a number of twips; "text", "page" and shares are for the whole table (setTableWidth).');
      }
      if (colIndexAlias(raw, op) !== undefined) {
        const columnCount = readTableGrid(tblEl).columns;
        assertColumnInRange('setColumnWidth', 'colIndex', colIdx, columnCount, `table has ${columnCount} columns`);
      }
      setGridColumnWidth(tblEl, colIdx, width);
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'addColumn': {
      const columnCount = readTableGrid(tblEl).columns;
      const given = pick<number>('afterIndex', undefined);
      const afterIdx = Number(given ?? columnCount - 1);
      if (given !== undefined) assertColumnInRange('addColumn', 'afterIndex', afterIdx, columnCount, `table has ${columnCount} grid columns`);
      const width = pick<number>('width', undefined);
      const owner = ast.sections.find((section) => section.nodes.includes(tableNode as Node));
      if (rowTracking()) {
        // Word marks the cells of a new column as inserted cells and records the old grid and widths. A row whose cell spans
        // the new column is replaced as a whole (old row deleted, new row inserted).
        const spanning = new Set(readTableGrid(tblEl).rows.filter((row) => row.cells.some((cell) => cell.span > 1 && cell.col <= afterIdx && cell.col + cell.span > afterIdx + 1)).map((row) => row.tr));
        const known = new Set(Array.from(tblEl.getElementsByTagName('w:tc')));
        const ctx = rowContext();
        const tracked = trackRowReplacements(tblEl, ctx, () => addGridColumn(tblEl, afterIdx, width === undefined ? undefined : Number(width), owner?.pageSetup), spanning);
        warnings.push(...tracked.result);
        revisionIds.push(...tracked.ids);
        for (const cell of Array.from(tblEl.getElementsByTagName('w:tc'))) {
          if (known.has(cell) || tracked.rows.has(cell.parentNode as Element)) continue;
          revisionIds.push(trackInsertedCell(cell, ctx));
        }
        tableNode.metadata.hasTrackedChanges = true;
      } else {
        warnings.push(...addGridColumn(tblEl, afterIdx, width === undefined ? undefined : Number(width), owner?.pageSetup));
      }
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'deleteColumn': {
      // Precedence: index > colIndex > col > columnIndex (nested params win
      // over flat within the same name; col order per colIndexAlias).
      const indexSrc = raw.index ?? op.index ?? colIndexAlias(raw, op);
      if (indexSrc === undefined) {
        throw new Error(
          `E_VALIDATION: deleteColumn requires a column index. Remedy: pass index (or colIndex) as an integer in [1, columns], counting from 1.`
        );
      }
      const targetCol = typeof indexSrc === 'number' || (typeof indexSrc === 'string' && indexSrc.trim() !== '') ? Number(indexSrc) : NaN;
      if (!Number.isInteger(targetCol)) {
        throw new Error(
          `E_VALIDATION: deleteColumn column index ${shown(targetCol)} out of bounds. Remedy: pass integer index.`
        );
      }
      {
        const maxLogical = readTableGrid(tblEl).columns;
        if (targetCol < 0 || targetCol >= maxLogical) {
          throw new Error(
            `E_VALIDATION: deleteColumn column index ${shown(targetCol)} out of bounds (the table has ${maxLogical} grid columns). Remedy: pass index in [1, ${maxLogical}], counting from 1.`
          );
        }
      }
      if (rowTracking()) {
        const ctx = rowContext();
        const grid = readTableGrid(tblEl);
        const hit = grid.rows.map((row) => cellCovering(row, targetCol));
        const markOf = (tc: Element, name: string): Element | undefined => {
          const tcPr = directChildren(tc, 'w:tcPr')[0];
          return tcPr ? directChildren(tcPr, name)[0] : undefined;
        };
        if (hit.some((cell) => !cell || cell.span > 1)) {
          // The column runs through a merged cell or a gap: Word replaces every row (old rows deleted, new rows inserted).
          const out = trackRowReplacements(tblEl, ctx, () => deleteGridColumn(tblEl, targetCol));
          revisionIds.push(...out.ids);
          tableNode.metadata.hasTrackedChanges = true;
          refreshTableNode(tableNode, tblEl);
          break;
        }
        // A row another change has already deleted needs no cell mark: its deletion covers the cell.
        const rowDeleted = (tc: Element): boolean => {
          const trPr = directChildren(tc.parentNode as Element, 'w:trPr')[0];
          return !!trPr && directChildren(trPr, 'w:del').length > 0;
        };
        const cells = hit.map((cell) => cell!.tc).filter((tc) => !rowDeleted(tc));
        if (cells.some((tc) => markOf(tc, 'w:cellDel'))) {
          throw new Error(`E_VALIDATION: deleteColumn ${targetCol + 1} is already deleted by a tracked change. Remedy: accept or reject that change first.`);
        }
        const pending = cells.filter((tc) => markOf(tc, 'w:cellIns')).length;
        if (pending === cells.length) {
          // A column that is still a pending insertion, by any author, goes without a trace: Word removes it outright.
          deleteGridColumn(tblEl, targetCol);
        } else if (pending > 0) {
          throw new Error(
            `E_VALIDATION: deleteColumn ${targetCol + 1} is only partly a pending insertion, and a cell cannot hold both an insertion and a deletion. ` +
              `Remedy: accept or reject the tracked column change first.`
          );
        } else {
          for (const tc of cells) revisionIds.push(...trackDeletedCell(tc, ctx));
          tableNode.metadata.hasTrackedChanges = true;
        }
      } else {
        deleteGridColumn(tblEl, targetCol);
      }
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'setBorder': {
      const sides = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'];
      const asked = String(pick<string>('border', undefined) || 'all');
      if (asked !== 'all' && asked !== 'none' && !sides.includes(asked)) {
        throw toError('E_VALIDATION', `setBorder border is '${asked}'`, `pass border as one of all, none, ${sides.join(', ')}.`);
      }
      const color = requireColour('color', pick<string>('color', undefined) || 'D1D5DB', { allowAuto: true });
      const sz = String(requireBorderSize('setBorder sz', pick<string | number>('sz', undefined) ?? (raw.size as string | number | undefined), 4));
      // `none` as the border or as the line style removes: Word's word for no line is `nil`.
      const style = String(pick<string>('val', undefined) || 'single');
      const val = asked === 'none' || style === 'none' ? 'nil' : style;
      if (!(BORDER_LINES as readonly string[]).includes(val)) {
        throw toError('E_VALIDATION', `setBorder val is '${style.slice(0, 30)}', which is not a Word line style`, `pass val as one of ${BORDER_LINES.join(', ')}.`);
      }
      const rowSrc = rowIndexAlias(raw, op);
      const colSrc = colIndexAlias(raw, op);
      const cellsOnly = rowSrc !== undefined || colSrc !== undefined;
      // A cell has no inside lines of its own.
      const wanted = asked === 'all' || asked === 'none' ? sides.slice(0, cellsOnly ? 4 : 6) : [asked];
      if (cellsOnly && wanted.some((side) => side.startsWith('inside'))) {
        throw toError('E_VALIDATION', `'${asked}' is a line between cells, which one row, column or cell does not have`, 'omit rowIndex and colIndex, or pass top, left, bottom or right.');
      }

      const draw = (borders: Element): void => {
        for (const side of wanted) {
          let edge = directChildren(borders, `w:${side}`)[0];
          if (!edge) {
            edge = createWordElement(tblEl.ownerDocument, `w:${side}`);
            borders.appendChild(edge);
          }
          for (const name of Array.from(edge.attributes).map((a) => a.name)) edge.removeAttribute(name);
          edge.setAttribute('w:val', val);
          if (val === 'nil') continue;
          edge.setAttribute('w:sz', sz);
          edge.setAttribute('w:space', '0');
          edge.setAttribute('w:color', color);
        }
        sortChildrenBySchema(borders, TBLBORDERS_CHILD_ORDER);
      };
      const childOf = (parent: Element, tag: string): Element => {
        let el = directChildren(parent, tag)[0];
        if (!el) {
          el = createWordElement(tblEl.ownerDocument, tag);
          if (tag.endsWith('Pr')) parent.insertBefore(el, parent.firstChild);
          else parent.appendChild(el);
        }
        return el;
      };

      if (!cellsOnly) {
        const tblPr = childOf(tblEl, 'w:tblPr');
        draw(childOf(tblPr, 'w:tblBorders'));
        sortChildrenBySchema(tblPr, TBLPR_CHILD_ORDER);
        // A line that a cell draws for itself would stay over the lines of the table.
        for (const cellBorders of Array.from(tblEl.getElementsByTagName('w:tcBorders'))) {
          for (const side of wanted) directChildren(cellBorders, `w:${side}`)[0]?.parentNode?.removeChild(directChildren(cellBorders, `w:${side}`)[0]);
          if (!cellBorders.getElementsByTagName('*').length) cellBorders.parentNode?.removeChild(cellBorders);
        }
      } else {
        if (rowSrc !== undefined) assertRowInRange('setBorder', 'rowIndex', Number(rowSrc), rows.length);
        const targets = rowSrc !== undefined ? [rows[Number(rowSrc)]] : Array.from(rows);
        const cells = targets.map((tr) => (colSrc === undefined ? directChildren(tr, 'w:tc') : [resolveTableCell(tr, Number(colSrc), 'setBorder')])).flat();
        for (const tc of cells) {
          const tcPr = childOf(tc, 'w:tcPr');
          draw(childOf(tcPr, 'w:tcBorders'));
          sortChildrenBySchema(tcPr, TCPR_CHILD_ORDER);
        }
      }
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'mergeCells': {
      // B-1 flat parity: accept fromRow/fromCol/toRow/toCol flat on the op
      // (mirrors the P pick() pattern); toRow/toCol default to fromRow/fromCol.
      const fromRow = Number(raw.fromRow ?? op.fromRow ?? 0);
      const fromCol = Number(raw.fromCol ?? op.fromCol ?? 0);
      const toRow = Number(raw.toRow ?? op.toRow ?? fromRow);
      const toCol = Number(raw.toCol ?? op.toCol ?? fromCol);
      for (const [name, v] of [['fromRow', fromRow], ['fromCol', fromCol], ['toRow', toRow], ['toCol', toCol]] as const) {
        if (!Number.isInteger(v)) {
          throw new Error(
            `E_VALIDATION: mergeCells requires integer indexes (got ${name}=${String(raw[name] ?? op[name])}). ` +
              `Remedy: pass integer fromRow/fromCol/toRow/toCol (e.g. { action:'table', target:'<tableId>', operation:'mergeCells', fromRow:1, fromCol:1, toRow:2, toCol:2 }).`
          );
        }
      }

      const columnCount = readTableGrid(tblEl).columns;
      assertRowInRange('mergeCells', 'fromRow', fromRow, rows.length);
      assertRowInRange('mergeCells', 'toRow', toRow, rows.length);
      assertColumnInRange('mergeCells', 'fromCol', fromCol, columnCount, `the table has ${columnCount} grid columns`);
      assertColumnInRange('mergeCells', 'toCol', toCol, columnCount, `the table has ${columnCount} grid columns`);
      if (toRow < fromRow || toCol < fromCol) {
        throw new Error(
          `E_VALIDATION: mergeCells range runs backwards (from ${shown(fromRow)},${shown(fromCol)} to ${shown(toRow)},${shown(toCol)}). Remedy: pass fromRow <= toRow and fromCol <= toCol, counting from 1.`
        );
      }
      // Merging keeps the text of every cell, as Word does, so a label repeated in each row shows that many times.
      const withText = readTableGrid(tblEl).rows.flatMap((row, r) => row.cells
        .map((cell) => ({ row: r, col: cell.col, text: blockText(cell.tc).trim(), continued: cell.vMerge === 'continue' || cell.hMerge === 'continue' }))
        .filter((cell) => !cell.continued && cell.text !== ''));
      const doMerge = () => mergeCellRange(tblEl, { top: fromRow, left: fromCol, bottom: toRow, right: toCol });
      let merged: ReturnType<typeof mergeCellRange>;
      if (rowTracking()) {
        const out = trackRowReplacements(tblEl, rowContext(), doMerge);
        merged = out.result;
        revisionIds.push(...out.ids);
        tableNode.metadata.hasTrackedChanges = true;
      } else {
        merged = doMerge();
      }
      if (merged.top !== fromRow || merged.left !== fromCol || merged.bottom !== toRow || merged.right !== toCol) {
        warnings.push(
          `mergeCells grew the range to include the merged cells it cut through: rows ${merged.top + 1} to ${merged.bottom + 1}, columns ${merged.left + 1} to ${merged.right + 1} were merged.`
        );
      }
      const stacked = withText.filter((cell) => cell.row >= merged.top && cell.row <= merged.bottom && cell.col >= merged.left && cell.col <= merged.right);
      if (stacked.length > 1) {
        const listed = stacked.slice(0, 6).map((cell) => `r${cell.row + 1}c${cell.col + 1} "${cell.text.slice(0, 30)}"`).join(', ');
        warnings.push(
          `mergeCells kept the text of ${stacked.length} cells in the merged cell, one paragraph each: ${listed}${stacked.length > 6 ? ', …' : ''}. ` +
            `To show one text, run updateCell on rowIndex ${merged.top + 1}, colIndex ${merged.left + 1}.`
        );
      }
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'splitCell': {
      // A column inside a merged cell names that cell; the cell is split into `columns` columns and `rows` rows.
      const { rowIndex, colIndex } = P;
      const grid = readTableGrid(tblEl);
      if (!Number.isInteger(rowIndex) || rowIndex < 0 || rowIndex >= grid.rows.length) {
        throw new Error(
          `E_VALIDATION: splitCell row index ${shown(rowIndex)} out of bounds (table has ${rows.length} rows). Remedy: pass rowIndex in [1, ${rows.length}], counting from 1.`
        );
      }
      if (!Number.isInteger(colIndex) || colIndex < 0) {
        throw new Error(
          `E_VALIDATION: splitCell column index ${shown(colIndex)} out of bounds. Remedy: pass colIndex >= 1 (columns are numbered from 1).`
        );
      }
      if (colIndex >= grid.columns) {
        throw new Error(
          `E_VALIDATION: splitCell column index ${shown(colIndex)} out of bounds (table has ${grid.columns} grid columns). Remedy: pass colIndex in [1, ${grid.columns}], counting from 1.`
        );
      }
      const doSplit = () => splitTableCell(tblEl, {
        row: rowIndex,
        col: colIndex,
        columns: pick<number>('columns', undefined),
        rows: pick<number>('rows', undefined),
      });
      if (rowTracking()) {
        const out = trackRowReplacements(tblEl, rowContext(), doSplit);
        revisionIds.push(...out.ids);
        tableNode.metadata.hasTrackedChanges = true;
      } else {
        doSplit();
      }
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'setHeaderRepeat': {
      const targetRowIdx = Number(rowIndexAlias(raw, op) ?? P.rowIndex ?? 0);
      if (rowIndexAlias(raw, op) !== undefined) assertRowInRange('setHeaderRepeat', 'rowIndex', targetRowIdx, rows.length);
      const tr = rows[targetRowIdx];
      if (tr && tblEl.ownerDocument) {
        let trPr = directChildren(tr, 'w:trPr')[0];
        if (!trPr) {
          trPr = createWordElement(tblEl.ownerDocument, 'w:trPr');
          tr.insertBefore(trPr, tr.firstChild);
        }
        let tblHeader = trPr.getElementsByTagName('w:tblHeader')[0];
        if (!tblHeader) {
          tblHeader = createWordElement(tblEl.ownerDocument, 'w:tblHeader');
          trPr.appendChild(tblHeader);
          sortChildrenBySchema(trPr, TRPR_CHILD_ORDER);
        }
      }
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'setCantSplit': {
      for (const tr of rows) {
        if (tblEl.ownerDocument) {
          let trPr = directChildren(tr, 'w:trPr')[0];
          if (!trPr) {
            trPr = createWordElement(tblEl.ownerDocument, 'w:trPr');
            tr.insertBefore(trPr, tr.firstChild);
          }
          let cantSplit = trPr.getElementsByTagName('w:cantSplit')[0];
          if (!cantSplit) {
            cantSplit = createWordElement(tblEl.ownerDocument, 'w:cantSplit');
            trPr.appendChild(cantSplit);
            sortChildrenBySchema(trPr, TRPR_CHILD_ORDER);
          }
        }
      }
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'setVerticalAlign': {
      const align = String(pick<string>('vAlign', undefined) || pick<string>('alignment', undefined) || 'center').toLowerCase();
      const rowSrc = rowIndexAlias(raw, op);
      const colSrc = colIndexAlias(raw, op);
      const targetRow = rowSrc !== undefined ? Number(rowSrc) : undefined;
      const targetCol = colSrc !== undefined ? Number(colSrc) : undefined;
      if (targetRow !== undefined && !Number.isInteger(targetRow)) {
        throw new Error(
          `E_VALIDATION: setVerticalAlign requires integer indexes (got rowIndex=${String(rowSrc)}). ` +
            `Remedy: pass integer rowIndex/row and colIndex/col.`
        );
      }
      if (targetRow !== undefined && (targetRow < 0 || !rows[targetRow])) {
        throw new Error(
          `E_VALIDATION: setVerticalAlign row index ${shown(targetRow)} out of bounds (table has ${rows.length} rows). ` +
            `Remedy: pass rowIndex in [1, ${rows.length}], counting from 1.`
        );
      }
      if (targetCol !== undefined && !Number.isInteger(targetCol)) {
        throw new Error(
          `E_VALIDATION: setVerticalAlign requires integer indexes (got colIndex=${String(colSrc)}). ` +
            `Remedy: pass integer rowIndex/row and colIndex/col.`
        );
      }
      if (targetRow === undefined && targetCol !== undefined) {
        let maxLogical = 0;
        for (const tr of rows) {
          const probe = findLogicalTableCell(tr, 0);
          if (probe.logicalWidth > maxLogical) maxLogical = probe.logicalWidth;
        }
        if ((targetCol as number) < 0 || (targetCol as number) >= maxLogical) {
          throw new Error(
            `E_VALIDATION: setVerticalAlign column index ${shown(targetCol)} out of bounds (table has ${maxLogical} logical columns). ` +
              `Remedy: pass colIndex in [1, ${maxLogical}], counting from 1.`
          );
        }
      }

      const applyVAlign = (tc: Element) => {
        let tcPr = directChildren(tc, 'w:tcPr')[0];
        if (!tcPr && tblEl.ownerDocument) {
          tcPr = createWordElement(tblEl.ownerDocument, 'w:tcPr');
          tc.insertBefore(tcPr, tc.firstChild);
        }
        if (tcPr && tblEl.ownerDocument) {
          let vAlignEl = tcPr.getElementsByTagName('w:vAlign')[0];
          if (!vAlignEl) {
            vAlignEl = createWordElement(tblEl.ownerDocument, 'w:vAlign');
            tcPr.appendChild(vAlignEl);
          }
          vAlignEl.setAttribute('w:val', align);
          sortChildrenBySchema(tcPr, TCPR_CHILD_ORDER);
        }
      };

      for (let r = 0; r < rows.length; r++) {
        if (targetRow !== undefined && r !== targetRow) continue;
        const tr = rows[r];
        if (targetCol !== undefined) {
          if (targetRow !== undefined) {
            const tc = resolveTableCell(tr, targetCol, 'setVerticalAlign');
            applyVAlign(tc);
          } else {
            const { tc, isCover } = findLogicalTableCell(tr, targetCol);
            if (tc && !isCover) {
              applyVAlign(tc);
            }
          }
        } else {
          const cells = rowCells(tr);
          for (let c = 0; c < cells.length; c++) {
            applyVAlign(cells[c]);
          }
        }
      }
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'setCellShading': {
      // E3: single-cell fill (flat + params shapes, mergeCells precedent).
      // Unlike setShading (row/zebra-wide), this touches exactly one cell.
      // row/col are accepted as aliases for rowIndex/colIndex (flat or
      // nested in params). Coordinates are REQUIRED — no (0,0) default.
      // Precedence per helpers: rowIndex > row; colIndex > col > columnIndex.
      const rowSrc = rowIndexAlias(raw, op);
      const colSrc = colIndexAlias(raw, op);
      if (rowSrc === undefined || colSrc === undefined) {
        throw new Error(
          `E_VALIDATION: setCellShading requires explicit rowIndex/row and colIndex/col (got row=${String(rowSrc)} col=${String(colSrc)}). ` +
            `Remedy: pass integer rowIndex/colIndex or row/col (e.g. { action:'table', target:'<tableId>', operation:'setCellShading', rowIndex:1, colIndex:2, fill:'FF0000' }).`
        );
      }
      const rowIndex = Number(rowSrc);
      const colIndex = Number(colSrc);
      for (const [name, v] of [['rowIndex', rowIndex], ['colIndex', colIndex]] as const) {
        if (!Number.isInteger(v)) {
          throw new Error(
            `E_VALIDATION: setCellShading requires integer indexes (got ${name}=${String(name === 'rowIndex' ? rowSrc : colSrc)}). ` +
              `Remedy: pass integer rowIndex/colIndex or row/col (e.g. { action:'table', target:'<tableId>', operation:'setCellShading', rowIndex:1, colIndex:2, fill:'FF0000' }).`
          );
        }
      }
      const tr = rows[rowIndex];
      if (!tr) {
        throw new Error(
          `E_VALIDATION: setCellShading row index ${shown(rowIndex)} out of bounds (table has ${rows.length} rows). ` +
            `Remedy: pass rowIndex in [1, ${rows.length}], counting from 1 (see inspect_document table dimensions).`
        );
      }
      const tc = resolveTableCell(tr, colIndex, 'setCellShading');
      const fillInput = resolveColourInput(raw.fill ?? op.fill);
      if (fillInput === undefined) {
        throw new Error(
          `E_VALIDATION: setCellShading requires fill (got no fill). ` +
            `Remedy: pass fill as 6 hex digits without '#', e.g. fill:'FF0000'.`
        );
      }
      const fill = String(fillInput).replace(/^#/, '');
      if (!/^[0-9A-Fa-f]{6}$/.test(fill)) {
        throw new Error(
          `E_VALIDATION: setCellShading requires a fill that is ${colourForms()} (got fill='${String(fillInput)}'). ` +
            `Remedy: pass fill as 6 hex digits, e.g. fill:'FF0000' or fill:'#FF0000', or a colour name such as 'red'.`
        );
      }
      const normFill = fill.toUpperCase();
      let tcPr = directChildren(tc, 'w:tcPr')[0];
      if (!tcPr) {
        tcPr = createWordElement(tblEl.ownerDocument, 'w:tcPr');
        tc.insertBefore(tcPr, tc.firstChild);
      }
      let shd = tcPr.getElementsByTagName('w:shd')[0];
      if (!shd) {
        shd = createWordElement(tblEl.ownerDocument, 'w:shd');
        tcPr.appendChild(shd);
      }
      shd.setAttribute('w:val', 'clear');
      shd.setAttribute('w:color', 'auto');
      shd.setAttribute('w:fill', normFill);
      sortChildrenBySchema(tcPr, TCPR_CHILD_ORDER);
      // Taste defaulting (explicit > guide > built-in): an explicit
      // textColor always wins; otherwise the guide header text applies when
      // the fresh fill is too dark for dark text (WCAG-gated, computed).
      let effectiveText = explicitTextColor ?? guideTextForFill(normFill);
      if (effectiveText === undefined) {
        const auto = autoTextForFill(normFill, firstExplicitCellTextColor(tc));
        if (auto) {
          effectiveText = auto;
          noteAutoText(warnings, warnedContrastPairs, normFill, auto, `cell (${shown(rowIndex)},${shown(colIndex)}) of table '${tableNode.id}'`);
        }
      }
      if (effectiveText && tblEl.ownerDocument) {
        paintCellTextColor(tc, tblEl.ownerDocument, effectiveText);
      }
      // Contrast guardrail: advisory only, never fails the op.
      warnIfLowContrast(warnings, warnedContrastPairs, normFill, effectiveText ?? firstExplicitCellTextColor(tc) ?? '000000', `cell (${shown(rowIndex)},${shown(colIndex)}) of table '${tableNode.id}'`);
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'setRowHeight': {
      // E3: explicit row height in DXA/twips (flat + params shapes).
      // row is accepted as an alias for rowIndex (flat or nested in
      // params). The row coordinate is REQUIRED — no row-0 default.
      // Precedence per rowIndexAlias: rowIndex > row.
      const rowSrc = rowIndexAlias(raw, op);
      if (rowSrc === undefined) {
        throw new Error(
          `E_VALIDATION: setRowHeight requires an explicit rowIndex/row (got rowIndex=undefined). ` +
            `Remedy: pass integer rowIndex or row (e.g. { action:'table', target:'<tableId>', operation:'setRowHeight', rowIndex:1, height:400, rule:'exact' }).`
        );
      }
      const rowIndex = Number(rowSrc);
      if (!Number.isInteger(rowIndex)) {
        throw new Error(
          `E_VALIDATION: setRowHeight requires an integer rowIndex (got rowIndex=${String(rowSrc)}). ` +
            `Remedy: pass integer rowIndex or row (e.g. { action:'table', target:'<tableId>', operation:'setRowHeight', rowIndex:1, height:400, rule:'exact' }).`
        );
      }
      const tr = rows[rowIndex];
      if (!tr) {
        throw new Error(
          `E_VALIDATION: setRowHeight row index ${shown(rowIndex)} out of bounds (table has ${rows.length} rows). ` +
            `Remedy: pass rowIndex in [1, ${rows.length}], counting from 1 (see inspect_document table dimensions).`
        );
      }
      const height = Number(raw.height ?? op.height);
      if (!Number.isInteger(height) || height <= 0) {
        throw new Error(
          `E_VALIDATION: setRowHeight requires height as a positive integer in DXA/twips (got height=${String(raw.height ?? op.height)}). ` +
            `Remedy: pass height as integer twips, e.g. height:400 with rule:'atLeast' (default), 'exact', or 'auto'.`
        );
      }
      const rule = String(raw.rule ?? op.rule ?? 'atLeast');
      if (rule !== 'atLeast' && rule !== 'exact' && rule !== 'auto') {
        throw new Error(
          `E_VALIDATION: setRowHeight rule must be 'atLeast'|'exact'|'auto' (got rule='${rule}'). ` +
            `Remedy: pass rule:'atLeast' (default), 'exact', or 'auto'.`
        );
      }
      let trPr = directChildren(tr, 'w:trPr')[0];
      if (!trPr) {
        trPr = createWordElement(tblEl.ownerDocument, 'w:trPr');
        tr.insertBefore(trPr, tr.firstChild);
      }
      let trHeight = trPr.getElementsByTagName('w:trHeight')[0];
      if (!trHeight) {
        trHeight = createWordElement(tblEl.ownerDocument, 'w:trHeight');
        trPr.appendChild(trHeight);
      }
      trHeight.setAttribute('w:val', String(height));
      trHeight.setAttribute('w:hRule', rule);
      sortChildrenBySchema(trPr, TRPR_CHILD_ORDER);
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'setTableWidth': {
      // Whole-table width (0.5.3). Every check runs before the first change; see operations/table-layout.ts.
      const owner = ast.sections.find((section) => section.nodes.includes(tableNode as Node));
      const request = parseTableWidth((key) => pick(key, undefined), owner?.pageSetup);
      const outcome = applyTableWidth(tblEl, rows, request, owner?.pageSetup);
      // A page width starts at the paper's edge, and a text width back at the margin.
      if (request.fromEdge) setTableIndent(tblEl, -sidesOf(owner?.pageSetup).left);
      else if (pick('width', undefined) === 'text') setTableIndent(tblEl, null);
      warnings.push(...outcome.warnings);
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'setRowHeights': {
      // Every row of this table (nested tables untouched); `auto` clears the height. See operations/table-layout.ts.
      const request = parseRowHeights((key) => pick(key, undefined));
      const outcome = applyRowHeights(tblEl, rows, request);
      warnings.push(...outcome.warnings);
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'setCellAlignment': {
      // Per-cell / per-column / per-row / whole-table horizontal alignment.
      // Writes w:jc on each targeted cell's OWN paragraphs (those in content
      // controls included — never into a nested table). Logical-column resolution
      // reuses resolveTableCell / findLogicalTableCell, so merged tables
      // behave exactly like setCellShading (cover cells reject loudly when
      // addressed directly, and are skipped for column-wide application).
      const alignRaw = raw.align ?? raw.alignment ?? op.align ?? op.alignment;
      if (alignRaw === undefined || alignRaw === null || String(alignRaw).trim() === '') {
        throw new Error(
          `E_VALIDATION: setCellAlignment requires align/alignment (got ${String(alignRaw)}). ` +
            `Remedy: pass align as 'left', 'center', or 'right' (e.g. { action:'table', target:'<tableId>', operation:'setCellAlignment', rowIndex:1, colIndex:2, align:'center' }).`
        );
      }
      const align = String(alignRaw).toLowerCase();
      if (align !== 'left' && align !== 'center' && align !== 'right') {
        throw new Error(
          `E_VALIDATION: setCellAlignment align must be 'left'|'center'|'right' (got '${String(alignRaw)}'). ` +
            `Remedy: pass align:'left', align:'center', or align:'right'.`
        );
      }
      const rowSrc = rowIndexAlias(raw, op);
      const colSrc = colIndexAlias(raw, op);
      let rowIndex: number | undefined;
      let colIndex: number | undefined;
      if (rowSrc !== undefined) {
        rowIndex = Number(rowSrc);
        if (!Number.isInteger(rowIndex)) {
          throw new Error(
            `E_VALIDATION: setCellAlignment requires integer indexes (got rowIndex=${String(rowSrc)}). ` +
              `Remedy: pass integer rowIndex/row and colIndex/col.`
          );
        }
        if (!rows[rowIndex]) {
          throw new Error(
            `E_VALIDATION: setCellAlignment row index ${shown(rowIndex)} out of bounds (table has ${rows.length} rows). ` +
              `Remedy: pass rowIndex in [1, ${rows.length}], counting from 1.`
          );
        }
      }
      if (colSrc !== undefined) {
        colIndex = Number(colSrc);
        if (!Number.isInteger(colIndex)) {
          throw new Error(
            `E_VALIDATION: setCellAlignment requires integer indexes (got colIndex=${String(colSrc)}). ` +
              `Remedy: pass integer rowIndex/row and colIndex/col.`
          );
        }
      }
      const applyAlign = (tc: Element) => {
        let ps = cellParagraphs(tc);
        if (ps.length === 0) {
          const p = createWordElement(tblEl.ownerDocument, 'w:p');
          tc.appendChild(p);
          ps = [p];
        }
        for (const p of ps) {
          let pPr = directChildren(p, 'w:pPr')[0];
          if (!pPr) {
            pPr = createWordElement(tblEl.ownerDocument, 'w:pPr');
            p.insertBefore(pPr, p.firstChild);
          }
          let jc = pPr.getElementsByTagName('w:jc')[0];
          if (!jc) {
            jc = createWordElement(tblEl.ownerDocument, 'w:jc');
            pPr.appendChild(jc);
          }
          jc.setAttribute('w:val', align);
          sortChildrenBySchema(pPr, PPR_CHILD_ORDER);
        }
      };
      if (rowIndex !== undefined && colIndex !== undefined) {
        applyAlign(resolveTableCell(rows[rowIndex], colIndex, 'setCellAlignment'));
      } else if (rowIndex !== undefined) {
        for (const tc of rowCells(rows[rowIndex])) applyAlign(tc);
      } else if (colIndex !== undefined) {
        let maxLogical = 0;
        for (const tr of rows) {
          const probe = findLogicalTableCell(tr, 0);
          if (probe.logicalWidth > maxLogical) maxLogical = probe.logicalWidth;
        }
        if (colIndex < 0 || colIndex >= maxLogical) {
          throw new Error(
            `E_VALIDATION: setCellAlignment column index ${shown(colIndex)} out of bounds (table has ${maxLogical} logical columns). ` +
              `Remedy: pass colIndex in [1, ${maxLogical}], counting from 1.`
          );
        }
        for (const tr of rows) {
          const { tc, isCover } = findLogicalTableCell(tr, colIndex);
          if (tc && !isCover) applyAlign(tc);
        }
      } else {
        for (const tr of rows) {
          for (const tc of rowCells(tr)) applyAlign(tc);
        }
      }
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'setTableAlignment': {
      if (!targetId) {
        throw toError(
          'E_VALIDATION',
          'Table operation "setTableAlignment" requires a target table node id.',
          'Pass target: "<tableNodeId>" in the operation payload.'
        );
      }
      const rawAlign = (
        (typeof raw === 'object' && raw !== null
          ? (raw as Record<string, unknown>).align ?? (raw as Record<string, unknown>).alignment
          : undefined) ??
        op.align ??
        op.alignment
      );
      const rawIndent = (raw as Record<string, unknown>).indent ?? (op as { indent?: unknown }).indent;
      const align = typeof rawAlign === 'string' ? rawAlign.toLowerCase() : '';
      if (rawIndent !== undefined) {
        if (align && align !== 'left') {
          throw toError('E_VALIDATION', `setTableAlignment: an indent is measured from the left margin, so it cannot go with align "${align}"`, 'leave out align, or give align "left".');
        }
        setTableIndent(tblEl, parseLength(rawIndent, 'setTableAlignment indent'));
        if (!align) {
          refreshTableNode(tableNode, tblEl);
          break;
        }
      }
      if (!align || !['left', 'center', 'right'].includes(align)) {
        throw toError(
          'E_VALIDATION',
          `Invalid table alignment "${rawAlign}". Expected "left", "center", or "right".`,
          'Pass align: "left" | "center" | "right" in the operation payload.'
        );
      }

      const doc = tblEl.ownerDocument;
      let tblPr = directChildren(tblEl, 'w:tblPr')[0];
      if (!tblPr) {
        tblPr = createWordElement(doc, 'w:tblPr');
        tblEl.insertBefore(tblPr, tblEl.firstChild);
      }

      let jc = directChildren(tblPr, 'w:jc')[0];
      if (!jc) {
        jc = createWordElement(doc, 'w:jc');
        tblPr.appendChild(jc);
      }
      jc.setAttribute('w:val', align);
      sortChildrenBySchema(tblPr, TBLPR_CHILD_ORDER);
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'setCellPadding': {
      // Per-cell / per-column / per-row / whole-table cell padding (w:tcMar).
      // padding is a uniform DXA number (all four sides) or a per-side
      // object { top?, left?, bottom?, right? } (flat or nested in params);
      // object sides left unspecified keep their existing value. Targeting
      // reuses resolveTableCell / findLogicalTableCell like setCellAlignment.
      const padRaw = raw.padding ?? op.padding;
      const sides: { top?: number; left?: number; bottom?: number; right?: number } = {};
      if (typeof padRaw === 'number') {
        if (!Number.isInteger(padRaw) || padRaw < 0) {
          throw new Error(
            `E_VALIDATION: setCellPadding padding must be a non-negative integer in DXA (got ${String(padRaw)}). ` +
              `Remedy: pass padding as integer twips, e.g. padding:100, or per-side padding:{ top:100, left:150 }.`
          );
        }
        sides.top = sides.left = sides.bottom = sides.right = padRaw;
      } else if (padRaw !== null && typeof padRaw === 'object' && !Array.isArray(padRaw)) {
        for (const side of ['top', 'left', 'bottom', 'right'] as const) {
          const v = (padRaw as Record<string, unknown>)[side];
          if (v === undefined) continue;
          const n = typeof v === 'number' ? v : Number(v);
          if (!Number.isInteger(n) || (n as number) < 0) {
            throw new Error(
              `E_VALIDATION: setCellPadding padding.${side} must be a non-negative integer in DXA (got ${String(v)}). ` +
                `Remedy: pass padding as integer twips, e.g. padding:{ ${side}:100 }.`
            );
          }
          sides[side] = n as number;
        }
        if (Object.keys(sides).length === 0) {
          throw new Error(
            `E_VALIDATION: setCellPadding padding object specifies no sides (got {}). ` +
              `Remedy: pass at least one of top|left|bottom|right, e.g. padding:{ top:100, left:150 }.`
          );
        }
      } else {
        throw new Error(
          `E_VALIDATION: setCellPadding requires padding (got ${padRaw === undefined ? 'no padding' : String(padRaw)}). ` +
            `Remedy: pass padding as a non-negative integer (uniform DXA) or a per-side object, e.g. padding:100 or padding:{ top:100, left:150, bottom:100, right:150 }.`
        );
      }
      const rowSrc = rowIndexAlias(raw, op);
      const colSrc = colIndexAlias(raw, op);
      let rowIndex: number | undefined;
      let colIndex: number | undefined;
      if (rowSrc !== undefined) {
        rowIndex = Number(rowSrc);
        if (!Number.isInteger(rowIndex)) {
          throw new Error(
            `E_VALIDATION: setCellPadding requires integer indexes (got rowIndex=${String(rowSrc)}). ` +
              `Remedy: pass integer rowIndex/row and colIndex/col.`
          );
        }
        if (!rows[rowIndex]) {
          throw new Error(
            `E_VALIDATION: setCellPadding row index ${shown(rowIndex)} out of bounds (table has ${rows.length} rows). ` +
              `Remedy: pass rowIndex in [1, ${rows.length}], counting from 1.`
          );
        }
      }
      if (colSrc !== undefined) {
        colIndex = Number(colSrc);
        if (!Number.isInteger(colIndex)) {
          throw new Error(
            `E_VALIDATION: setCellPadding requires integer indexes (got colIndex=${String(colSrc)}). ` +
              `Remedy: pass integer rowIndex/row and colIndex/col.`
          );
        }
      }
      const applyPad = (tc: Element) => {
        let tcPr = directChildren(tc, 'w:tcPr')[0];
        if (!tcPr) {
          tcPr = createWordElement(tblEl.ownerDocument, 'w:tcPr');
          tc.insertBefore(tcPr, tc.firstChild);
        }
        let tcMar = tcPr.getElementsByTagName('w:tcMar')[0];
        if (!tcMar) {
          tcMar = createWordElement(tblEl.ownerDocument, 'w:tcMar');
          tcPr.appendChild(tcMar);
        }
        for (const side of ['top', 'left', 'bottom', 'right'] as const) {
          const v = sides[side];
          if (v === undefined) continue;
          let el = directChildren(tcMar as Element, `w:${side}`)[0];
          if (!el) {
            el = createWordElement(tblEl.ownerDocument, `w:${side}`);
            tcMar.appendChild(el);
          }
          el.setAttribute('w:w', String(v));
          el.setAttribute('w:type', 'dxa');
        }
        sortChildrenBySchema(tcPr, TCPR_CHILD_ORDER);
      };
      if (rowIndex !== undefined && colIndex !== undefined) {
        applyPad(resolveTableCell(rows[rowIndex], colIndex, 'setCellPadding'));
      } else if (rowIndex !== undefined) {
        for (const tc of rowCells(rows[rowIndex])) applyPad(tc);
      } else if (colIndex !== undefined) {
        let maxLogical = 0;
        for (const tr of rows) {
          const probe = findLogicalTableCell(tr, 0);
          if (probe.logicalWidth > maxLogical) maxLogical = probe.logicalWidth;
        }
        if (colIndex < 0 || colIndex >= maxLogical) {
          throw new Error(
            `E_VALIDATION: setCellPadding column index ${shown(colIndex)} out of bounds (table has ${maxLogical} logical columns). ` +
              `Remedy: pass colIndex in [1, ${maxLogical}], counting from 1.`
          );
        }
        for (const tr of rows) {
          const { tc, isCover } = findLogicalTableCell(tr, colIndex);
          if (tc && !isCover) applyPad(tc);
        }
      } else {
        for (const tr of rows) {
          for (const tc of rowCells(tr)) applyPad(tc);
        }
      }
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'setCellTextColor': {
      // Header-capable text color (row 0 = header row): writes w:color on the
      // runs of each targeted cell's OWN paragraphs (those in content controls
      // included — never into a nested table). Targeting mirrors setCellAlignment:
      // cell (row+col), row, column, or whole table when both omitted.
      // `textColor` is the name setShading and setCellShading use for the same thing, so it is
      // accepted here as an alias of `color` (an agent that learnt one name tries the other).
      const colorInput = resolveColourInput(raw.color ?? op.color ?? raw.textColor ?? op.textColor, { allowAuto: true });
      if (colorInput === undefined || colorInput === null || String(colorInput).trim() === '') {
        throw new Error(
          `E_VALIDATION: setCellTextColor requires color (got no color). ` +
            `Remedy: pass color as 6 hex digits without '#', e.g. color:'FFFFFF' for white header text.`
        );
      }
      const color = String(colorInput).replace(/^#/, '');
      const autoColor = color === 'auto';
      if (!autoColor && !/^[0-9A-Fa-f]{6}$/.test(color)) {
        throw new Error(
          `E_VALIDATION: setCellTextColor requires ${colourForms({ allowAuto: true })} (got color='${String(colorInput)}'). ` +
            `Remedy: pass color as 6 hex digits, e.g. color:'FFFFFF' or color:'#FFFFFF', or a colour name such as 'white'.`
        );
      }
      const normColor = autoColor ? 'auto' : color.toUpperCase();
      const cellFillOf = (tc: Element): string => {
        const tcPr = directChildren(tc, 'w:tcPr')[0];
        const shd = tcPr ? directChildren(tcPr, 'w:shd')[0] : undefined;
        const v = shd?.getAttribute('w:fill');
        return v && /^[0-9A-Fa-f]{6}$/.test(v) ? v.toUpperCase() : 'FFFFFF';
      };
      const applyTextColor = (tc: Element, rIdx: number, cIdx: number) => {
        let ps = cellParagraphs(tc);
        if (ps.length === 0) {
          const p = createWordElement(tblEl.ownerDocument, 'w:p');
          tc.appendChild(p);
          ps = [p];
        }
        for (const p of ps) {
          const runs = paragraphRuns(p);
          for (const r of runs) {
            let rPr = directChildren(r, 'w:rPr')[0];
            if (!rPr && tblEl.ownerDocument) {
              rPr = createWordElement(tblEl.ownerDocument, 'w:rPr');
              r.insertBefore(rPr, r.firstChild);
            }
            if (rPr && tblEl.ownerDocument) {
              let colorEl = rPr.getElementsByTagName('w:color')[0];
              if (!colorEl) {
                colorEl = createWordElement(tblEl.ownerDocument, 'w:color');
                rPr.appendChild(colorEl);
              }
              colorEl.setAttribute('w:val', normColor);
              sortChildrenBySchema(rPr, RPR_CHILD_ORDER);
            }
          }
        }
        // Contrast guardrail: advisory only, never fails the op.
        if (!autoColor) warnIfLowContrast(warnings, warnedContrastPairs, cellFillOf(tc), normColor, `cell (${rIdx + 1},${cIdx + 1}) of table '${tableNode.id}'`);
      };
      const tRowSrc = rowIndexAlias(raw, op);
      const tColSrc = colIndexAlias(raw, op);
      let tRowIndex: number | undefined;
      let tColIndex: number | undefined;
      if (tRowSrc !== undefined) {
        tRowIndex = Number(tRowSrc);
        if (!Number.isInteger(tRowIndex)) {
          throw new Error(
            `E_VALIDATION: setCellTextColor requires integer indexes (got rowIndex=${String(tRowSrc)}). ` +
              `Remedy: pass integer rowIndex/row and colIndex/col.`
          );
        }
        if (!rows[tRowIndex]) {
          throw new Error(
            `E_VALIDATION: setCellTextColor row index ${shown(tRowIndex)} out of bounds (table has ${rows.length} rows). ` +
              `Remedy: pass rowIndex in [1, ${rows.length}], counting from 1.`
          );
        }
      }
      if (tColSrc !== undefined) {
        tColIndex = Number(tColSrc);
        if (!Number.isInteger(tColIndex)) {
          throw new Error(
            `E_VALIDATION: setCellTextColor requires integer indexes (got colIndex=${String(tColSrc)}). ` +
              `Remedy: pass integer rowIndex/row and colIndex/col.`
          );
        }
      }
      if (tRowIndex !== undefined && tColIndex !== undefined) {
        applyTextColor(resolveTableCell(rows[tRowIndex], tColIndex, 'setCellTextColor'), tRowIndex, tColIndex);
      } else if (tRowIndex !== undefined) {
        const cells = rowCells(rows[tRowIndex]);
        cells.forEach((tc, cIdx) => applyTextColor(tc, tRowIndex as number, cIdx));
      } else if (tColIndex !== undefined) {
        let maxLogical = 0;
        for (const tr of rows) {
          const probe = findLogicalTableCell(tr, 0);
          if (probe.logicalWidth > maxLogical) maxLogical = probe.logicalWidth;
        }
        if ((tColIndex as number) < 0 || (tColIndex as number) >= maxLogical) {
          throw new Error(
            `E_VALIDATION: setCellTextColor column index ${shown(tColIndex)} out of bounds (table has ${maxLogical} logical columns). ` +
              `Remedy: pass colIndex in [1, ${maxLogical}], counting from 1.`
          );
        }
        rows.forEach((tr, rIdx) => {
          const { tc, isCover } = findLogicalTableCell(tr, tColIndex as number);
          if (tc && !isCover) applyTextColor(tc, rIdx, tColIndex as number);
        });
      } else {
        rows.forEach((tr, rIdx) => {
          rowCells(tr).forEach((tc, cIdx) => applyTextColor(tc, rIdx, cIdx));
        });
      }
      refreshTableNode(tableNode, tblEl);
      break;
    }
    case 'setKeepTogether': {
      // Pagination guard for signature-style tables: every row cantSplit (no
      // row ever straddles a page break) plus keepNext on all cell paragraphs
      // except the last row, so Word lays the whole table out as one block
      // (moves to the next page intact instead of widowing rows). Additive
      // only: existing keepNext markers and the last row are left alone.
      for (const tr of rows) {
        if (tblEl.ownerDocument) {
          let trPr = directChildren(tr, 'w:trPr')[0];
          if (!trPr) {
            trPr = createWordElement(tblEl.ownerDocument, 'w:trPr');
            tr.insertBefore(trPr, tr.firstChild);
          }
          if (!trPr.getElementsByTagName('w:cantSplit')[0]) {
            trPr.appendChild(createWordElement(tblEl.ownerDocument, 'w:cantSplit'));
            sortChildrenBySchema(trPr, TRPR_CHILD_ORDER);
          }
        }
      }
      rows.forEach((tr, rIdx) => {
        if (rIdx === rows.length - 1 || !tblEl.ownerDocument) return;
        for (const tc of rowCells(tr)) {
          let ps = cellParagraphs(tc);
          if (ps.length === 0) {
            const p = createWordElement(tblEl.ownerDocument, 'w:p');
            tc.appendChild(p);
            ps = [p];
          }
          for (const p of ps) {
            let pPr = directChildren(p, 'w:pPr')[0];
            if (!pPr) {
              pPr = createWordElement(tblEl.ownerDocument, 'w:pPr');
              p.insertBefore(pPr, p.firstChild);
            }
            if (!pPr.getElementsByTagName('w:keepNext')[0]) {
              pPr.appendChild(createWordElement(tblEl.ownerDocument, 'w:keepNext'));
              sortChildrenBySchema(pPr, PPR_CHILD_ORDER);
            }
          }
        }
      });
      refreshTableNode(tableNode, tblEl);
      break;
    }
    default:
      throw new Error(`table.${P.op} is not supported yet`);
  }
  return { warnings, ...(revisionIds.length ? { revisionIds } : {}), ...(notTracked ? { notTracked } : {}) };
}
