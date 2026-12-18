/** A row, a column or a block of cells of a table, addressed as `<tableId>:r2`, `<tableId>:c3` or `<tableId>:r2c1-r5c3`, counting from 1. */
import { readTableGrid } from '../ooxml/table-grid';

export interface CellRange {
  tableId: string;
  top: number;
  left: number;
  bottom: number;
  right: number;
}

const RANGE = /^(.+?):(?:r(\d+)|c(\d+)|r(\d+)c(\d+)-r(\d+)c(\d+))$/;

/** The range an id names, or null when it names anything else. A whole row or column runs to `Infinity`. */
export function parseCellRange(id: unknown): CellRange | null {
  if (typeof id !== 'string') return null;
  const found = RANGE.exec(id);
  if (!found) return null;
  const [, tableId, row, column, top, left, bottom, right] = found;
  if (row) return { tableId, top: Number(row), left: 1, bottom: Number(row), right: Infinity };
  if (column) return { tableId, top: 1, left: Number(column), bottom: Infinity, right: Number(column) };
  return { tableId, top: Number(top), left: Number(left), bottom: Number(bottom), right: Number(right) };
}

export interface RangeCell {
  tc: Element;
  /** Row and grid column where the cell starts, from 1. */
  row: number;
  col: number;
}

/** The cells that start in the range and show text of their own. Refuses a range that lies outside the table. */
export function cellsInRange(tbl: Element, range: CellRange, label: string): RangeCell[] {
  const grid = readTableGrid(tbl);
  const rows = grid.rows.length;
  const inside = range.top >= 1 && range.left >= 1 && range.top <= range.bottom && range.left <= range.right
    && range.top <= rows && range.left <= grid.columns && (range.bottom === Infinity || range.bottom <= rows) && (range.right === Infinity || range.right <= grid.columns);
  if (!inside) {
    throw new Error(
      `E_VALIDATION: ${label} lies outside the table, which has ${rows} row${rows === 1 ? '' : 's'} and ${grid.columns} column${grid.columns === 1 ? '' : 's'}. ` +
        'Remedy: count rows and columns from 1, and write a block as r<first>c<first>-r<last>c<last>.'
    );
  }
  const out: RangeCell[] = [];
  grid.rows.forEach((row, index) => {
    if (index + 1 < range.top || index + 1 > range.bottom) return;
    for (const cell of row.cells) {
      if (cell.vMerge === 'continue' || cell.hMerge === 'continue') continue;
      if (cell.col + 1 >= range.left && cell.col + 1 <= range.right) out.push({ tc: cell.tc, row: index + 1, col: cell.col + 1 });
    }
  });
  return out;
}
