/**
 * Adding, deleting and sizing columns on the table grid, as Word does for a table without merged cells, and keeping
 * every row aligned for a table with them.
 *
 * Add: the new column is as wide as the column now at its position (the last column when it goes at the end); the
 * other columns keep their width, so the table grows and `w:tblW` follows. A cell that spans the new position gets
 * wider; every other row gets a new cell with the formatting of its neighbour. Delete: the other columns keep their
 * width and the table shrinks; a merged cell over the column loses one column of span and its width.
 */
import { toError } from '../errors';
import type { PageSetupProperties } from '../ast';
import { createWordElement } from '../ooxml/ns';
import { ensureTableGrid, sortChildrenBySchema, TBLPR_CHILD_ORDER } from '../ooxml/schema-order';
import { cellCovering, columnWidths, readTableGrid, type GridRow, type TableGrid } from '../ooxml/table-grid';
import { cellFrom, convertLegacyMerges, removeWithEmptyWrappers, setCellLayout } from './table-merge';
import { containerWidth, scaleGrid } from './table-layout';

/** A column narrower than this (1 pt) cannot hold anything; 22 in is the widest table Word shows. */
const MIN_COLUMN_TWIPS = 20;
const MAX_TWIPS = 22 * 1440;

const fail = (message: string, remedy: string): never => {
  throw toError('E_VALIDATION', message, remedy);
};

function kids(el: Element): Element[] {
  return Array.from(el.childNodes as unknown as Element[]).filter((node) => node.nodeType === 1);
}

function child(el: Element, tag: string): Element | undefined {
  return kids(el).find((node) => node.tagName === tag);
}

function numberAttr(el: Element | undefined, name: string): number | null {
  const raw = el?.getAttribute(name);
  if (raw === null || raw === undefined || raw.trim() === '') return null;
  const value = Number(raw);
  return Number.isFinite(value) ? value : null;
}

const sum = (values: number[]): number => values.reduce((total, value) => total + value, 0);

/** The width of the table as `w:tblW` states it. */
function tableWidth(tbl: Element): { type: string; w: number | null } {
  const tblPr = child(tbl, 'w:tblPr');
  const tblW = tblPr && child(tblPr, 'w:tblW');
  return { type: tblW?.getAttribute('w:type') ?? 'auto', w: numberAttr(tblW, 'w:w') };
}

function setTableWidthDxa(tbl: Element, twips: number): void {
  let tblPr = child(tbl, 'w:tblPr');
  if (!tblPr) {
    tblPr = createWordElement(tbl.ownerDocument!, 'w:tblPr');
    tbl.insertBefore(tblPr, tbl.firstChild);
  }
  let tblW = child(tblPr, 'w:tblW');
  if (!tblW) {
    tblW = createWordElement(tbl.ownerDocument!, 'w:tblW');
    tblPr.appendChild(tblW);
  }
  tblW.setAttribute('w:w', String(Math.round(twips)));
  tblW.setAttribute('w:type', 'dxa');
  sortChildrenBySchema(tblPr, TBLPR_CHILD_ORDER);
}

/** Replaces the columns of `w:tblGrid` with columns of these widths. */
function writeGrid(tbl: Element, widths: number[]): void {
  const tblGrid = child(tbl, 'w:tblGrid')!;
  const old = kids(tblGrid).filter((node) => node.tagName === 'w:gridCol');
  if (old.length === widths.length) {
    old.forEach((col, i) => col.setAttribute('w:w', String(Math.round(widths[i]))));
    return;
  }
  const anchor = old.length ? old[old.length - 1].nextSibling : null;
  for (const col of old) tblGrid.removeChild(col);
  for (const width of widths) {
    const col = createWordElement(tblGrid.ownerDocument!, 'w:gridCol');
    col.setAttribute('w:w', String(Math.round(width)));
    tblGrid.insertBefore(col, anchor);
  }
}

function isDxa(tc: Element): boolean {
  const tcPr = child(tc, 'w:tcPr');
  const tcW = tcPr && child(tcPr, 'w:tcW');
  return !tcW || (tcW.getAttribute('w:type') ?? 'dxa') === 'dxa';
}

/** Gives every cell the width of the grid columns it covers, and the empty areas before and after rows theirs. */
function writeCellWidths(grid: TableGrid, widths: number[]): void {
  for (const row of grid.rows) {
    for (const cell of row.cells) {
      if (isDxa(cell.tc)) setCellLayout(cell.tc, { width: sum(widths.slice(cell.col, cell.col + cell.span)) });
    }
    const trPr = child(row.tr, 'w:trPr');
    for (const [side, from, count] of [['Before', 0, row.before], ['After', row.end, row.after]] as const) {
      const w = trPr && child(trPr, `w:w${side}`);
      if (w && count > 0 && (w.getAttribute('w:type') ?? 'dxa') === 'dxa') w.setAttribute('w:w', String(sum(widths.slice(from, from + count))));
    }
  }
}

/** Grows or shrinks the empty grid columns before or after a row. */
function adjustEmptyArea(row: GridRow, side: 'Before' | 'After', columns: number, twips: number): void {
  const trPr = child(row.tr, 'w:trPr');
  const count = trPr && child(trPr, `w:grid${side}`);
  if (!trPr || !count) return;
  const next = (numberAttr(count, 'w:val') ?? 0) + columns;
  const w = child(trPr, `w:w${side}`);
  if (next <= 0) {
    trPr.removeChild(count);
    if (w) trPr.removeChild(w);
    return;
  }
  count.setAttribute('w:val', String(next));
  if (w && (w.getAttribute('w:type') ?? 'dxa') === 'dxa') w.setAttribute('w:w', String(Math.max(0, (numberAttr(w, 'w:w') ?? 0) + twips)));
}

function cellWidth(tc: Element): number | null {
  const tcPr = child(tc, 'w:tcPr');
  const tcW = tcPr && child(tcPr, 'w:tcW');
  return tcW && (tcW.getAttribute('w:type') ?? 'dxa') === 'dxa' ? numberAttr(tcW, 'w:w') : null;
}

function checkWidth(operation: string, width: number): void {
  if (!Number.isInteger(width) || width < MIN_COLUMN_TWIPS || width > MAX_TWIPS) {
    fail(
      `${operation} width ${JSON.stringify(width)} is outside the supported range (a whole number from ${MIN_COLUMN_TWIPS} to ${MAX_TWIPS} twips)`,
      `pass a whole number of twips from ${MIN_COLUMN_TWIPS} to ${MAX_TWIPS} (1440 per inch)`,
    );
  }
}

/** Scales `widths` to add up to `target`. The column at `keep` (a width the caller asked for) keeps its width and the others make room. */
function fitColumns(widths: number[], target: number, keep: number | null): number[] {
  const kept = keep === null ? 0 : widths[keep];
  const others = widths.filter((_, i) => i !== keep);
  const room = target - kept;
  const scaled = room >= MIN_COLUMN_TWIPS * others.length ? scaleGrid(others, room) : null;
  if (!scaled || scaled.some((w) => w < MIN_COLUMN_TWIPS)) {
    return fail(
      `addColumn width ${kept} leaves no room for the other columns: the table has to stay ${target} twips wide to fit, and each column needs at least ${MIN_COLUMN_TWIPS}`,
      `pass a smaller width (at most ${target - MIN_COLUMN_TWIPS * others.length}), or leave width out so every column is scaled`,
    );
  }
  if (keep === null) return scaled;
  return [...scaled.slice(0, keep), kept, ...scaled.slice(keep)];
}

/**
 * Inserts a column after grid column `afterIndex` (from 0). Returns warnings.
 */
export function addGridColumn(tbl: Element, afterIndex: number, requestedWidth: number | undefined, pageSetup: PageSetupProperties | null | undefined): string[] {
  convertLegacyMerges(tbl);
  ensureTableGrid(tbl);
  const grid = readTableGrid(tbl);
  const old = columnWidths(grid);
  const position = afterIndex + 1;
  if (!Number.isInteger(position) || position < 1 || position > grid.columns) {
    return fail(
      `addColumn column index ${afterIndex + 1} is out of bounds (the table has ${grid.columns} grid columns)`,
      `pass afterIndex in [1, ${grid.columns}], counting from 1`,
    );
  }
  const width = requestedWidth ?? (position < grid.columns ? old[position] : old[grid.columns - 1]);
  checkWidth('addColumn', width);
  const before = tableWidth(tbl);
  const widths = [...old.slice(0, position), width, ...old.slice(position)];

  // Decision 7: a table that fitted its space keeps fitting it. The columns are scaled in proportion (a width the caller asked for is kept),
  // which is a deliberate difference from Word's automation, where the table grows past the margin. A table that was already wider than
  // its space is left to grow. A percentage table keeps its percentage, and its grid keeps its total so the ratios stay exact.
  // Everything is decided here, before the first change, so a refusal leaves the table as it was.
  const warnings: string[] = [];
  const container = containerWidth(tbl, pageSetup);
  const oldTotal = sum(old);
  const total = sum(widths);
  let target: number | null = null;
  if (before.type === 'dxa' && container.twips !== null && total > container.twips && oldTotal <= container.twips) target = container.twips;
  else if (before.type === 'pct' && total > oldTotal) target = oldTotal;
  let finalWidths = widths;
  if (target !== null) {
    finalWidths = fitColumns(widths, target, requestedWidth !== undefined ? position : null);
    const share = Math.round((finalWidths[position === 0 ? 1 : 0] / widths[position === 0 ? 1 : 0]) * 100);
    const space = before.type === 'pct' ? `its width of ${Math.round((before.w ?? 5000) / 50)} percent` : `${container.label} (${Math.round((target / 1440) * 100) / 100} in)`;
    warnings.push(`addColumn scaled the columns to ${share}% of their width so the table still fits ${space}`);
  }
  writeGrid(tbl, finalWidths);

  for (const row of grid.rows) {
    const left = position > 0 ? cellCovering(row, position - 1) : undefined;
    const right = position < row.end ? cellCovering(row, position) : undefined;
    if (left && right && left === right) {
      const current = cellWidth(left.tc);
      setCellLayout(left.tc, { span: left.span + 1, ...(current !== null ? { width: current + width } : {}) });
    } else if (position < row.before) {
      adjustEmptyArea(row, 'Before', 1, width);
    } else if (position > row.end) {
      if (position <= row.end + row.after) adjustEmptyArea(row, 'After', 1, width);
    } else {
      const model = left ?? right ?? row.cells[0];
      if (!model) continue;
      const made = cellFrom(model.tc, { width, span: 1 });
      if (left) left.tc.parentNode!.insertBefore(made, left.tc.nextSibling);
      else right!.tc.parentNode!.insertBefore(made, right!.tc);
    }
  }

  const after = readTableGrid(tbl);
  writeCellWidths(after, finalWidths);
  if (before.type === 'dxa') setTableWidthDxa(tbl, sum(finalWidths));
  return warnings;
}

/** Removes grid column `col` (from 0). A merged cell over it loses one column of span and its width. */
export function deleteGridColumn(tbl: Element, col: number): void {
  convertLegacyMerges(tbl);
  ensureTableGrid(tbl);
  const grid = readTableGrid(tbl);
  const old = columnWidths(grid);
  if (!Number.isInteger(col) || col < 0 || col >= grid.columns) {
    return fail(`deleteColumn column index ${col + 1} is out of bounds (the table has ${grid.columns} grid columns)`, `pass index in [1, ${grid.columns}], counting from 1`);
  }
  for (const row of grid.rows) {
    const cell = cellCovering(row, col);
    if (cell && cell.span === 1 && row.cells.length === 1) {
      return fail(
        `deleteColumn would leave row ${row.cells[0].row + 1} without a cell (the table has one column there)`,
        'delete the table or the row instead, or keep at least one column',
      );
    }
  }
  const before = tableWidth(tbl);
  const removed = old[col];
  for (const row of grid.rows) {
    const cell = cellCovering(row, col);
    if (!cell) {
      if (col < row.before) adjustEmptyArea(row, 'Before', -1, -removed);
      else if (col >= row.end && col < row.end + row.after) adjustEmptyArea(row, 'After', -1, -removed);
    } else if (cell.span > 1) {
      const current = cellWidth(cell.tc);
      setCellLayout(cell.tc, { span: cell.span - 1, ...(current !== null ? { width: Math.max(MIN_COLUMN_TWIPS, current - removed) } : {}) });
    } else {
      removeWithEmptyWrappers(cell.tc, row.tr);
    }
  }
  const widths = [...old.slice(0, col), ...old.slice(col + 1)];
  writeGrid(tbl, widths);
  if (before.type === 'dxa') setTableWidthDxa(tbl, sum(widths));
}

/** Sets the width of every grid column. A merged cell takes the sum of the columns it covers. */
export function setGridColumnWidths(tbl: Element, widths: number[]): void {
  convertLegacyMerges(tbl);
  ensureTableGrid(tbl);
  const grid = readTableGrid(tbl);
  if (widths.length !== grid.columns) {
    fail(
      `setColumnWidths got ${widths.length} widths for a table of ${grid.columns} grid columns`,
      `pass exactly ${grid.columns} widths, one per grid column (a merged cell covers several), e.g. widths:[${Array.from({ length: grid.columns }, (_, i) => widths[i] ?? 2000).join(', ')}]`,
    );
  }
  widths.forEach((w, i) => checkWidth(`setColumnWidths widths[${i}]`, w));
  writeGrid(tbl, widths);
  writeCellWidths(readTableGrid(tbl), widths);
  setTableWidthDxa(tbl, sum(widths));
  const tblPr = child(tbl, 'w:tblPr')!;
  let layout = child(tblPr, 'w:tblLayout');
  if (!layout) {
    layout = createWordElement(tbl.ownerDocument!, 'w:tblLayout');
    tblPr.appendChild(layout);
  }
  layout.setAttribute('w:type', 'fixed');
  sortChildrenBySchema(tblPr, TBLPR_CHILD_ORDER);
}

/** Sets the width of one grid column. */
export function setGridColumnWidth(tbl: Element, col: number, width: number): void {
  const grid = readTableGrid(tbl);
  const widths = columnWidths(grid);
  if (!Number.isInteger(col) || col < 0 || col >= grid.columns) {
    fail(`setColumnWidth column index ${col + 1} is out of bounds (the table has ${grid.columns} grid columns)`, `pass colIndex in [1, ${grid.columns}], counting from 1`);
  }
  checkWidth('setColumnWidth', width);
  widths[col] = width;
  setGridColumnWidths(tbl, widths);
}
