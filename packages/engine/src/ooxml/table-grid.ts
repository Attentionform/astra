/**
 * The cell grid of a table, as a reader sees it.
 *
 * A table is a list of rows, a row is a list of cells, and a cell covers one or more grid columns (`gridSpan`).
 * A cell can also be merged downwards (`vMerge`: the first cell is `restart`, the cells below it `continue`).
 * Rows and cells can sit inside a content control (`w:sdt`) or a custom XML element, so a reader that looks only
 * at direct `w:tr` and `w:tc` children miscounts them. Every reader of table structure goes through this file.
 *
 * Columns are counted in grid columns, which is what a user sees, not in physical cells.
 */

/** Elements that may wrap a row or a cell without changing what it is. */
const WRAPPERS = new Set(['w:sdt', 'w:sdtContent', 'w:customXml']);

function elementKids(parent: Element): Element[] {
  const out: Element[] = [];
  const kids = parent.childNodes;
  for (let i = 0; i < kids.length; i++) {
    if (kids[i].nodeType === 1) out.push(kids[i] as Element);
  }
  return out;
}

function through(parent: Element, tag: string): Element[] {
  const out: Element[] = [];
  for (const el of elementKids(parent)) {
    if (el.tagName === tag) out.push(el);
    else if (WRAPPERS.has(el.tagName)) out.push(...through(el, tag));
  }
  return out;
}

/** The rows of a table in order, including rows inside content controls; the rows of a nested table are not included. */
export function tableRows(tbl: Element): Element[] {
  return through(tbl, 'w:tr');
}

/** The cells of a row in order, including cells inside content controls. */
export function rowCells(tr: Element): Element[] {
  return through(tr, 'w:tc');
}

export type MergeState = 'restart' | 'continue' | null;

export interface GridCell {
  tc: Element;
  /** Row index, from 0. */
  row: number;
  /** First grid column the cell covers, from 0. */
  col: number;
  /** Grid columns covered. */
  span: number;
  /** Vertical merge: `restart` begins a merge, `continue` belongs to the cell above. */
  vMerge: MergeState;
  /** Legacy horizontal merge (`w:hMerge`); the writers turn it into `gridSpan`. */
  hMerge: MergeState;
}

export interface GridRow {
  tr: Element;
  /** Grid columns left empty before the first cell (`w:gridBefore`). */
  before: number;
  /** Grid columns left empty after the last cell (`w:gridAfter`). */
  after: number;
  cells: GridCell[];
  /** The grid column after the last cell. */
  end: number;
}

export interface TableGrid {
  tbl: Element;
  rows: GridRow[];
  /** Grid columns of the widest row and of `w:tblGrid`. */
  columns: number;
  /** The widths in `w:tblGrid`, in twips, or null when it is missing or has an entry that is not a number. */
  widths: number[] | null;
}

function child(parent: Element, tag: string): Element | undefined {
  return elementKids(parent).find((el) => el.tagName === tag);
}

function wholeNumber(el: Element | undefined, attribute: string): number | null {
  const raw = el?.getAttribute(attribute);
  if (raw === null || raw === undefined || raw.trim() === '') return null;
  const value = Number(raw);
  return Number.isInteger(value) ? value : null;
}

function mergeState(tcPr: Element | undefined, tag: string): MergeState {
  const el = tcPr ? child(tcPr, tag) : undefined;
  if (!el) return null;
  return (el.getAttribute('w:val') ?? '').toLowerCase() === 'restart' ? 'restart' : 'continue';
}

/** The widths in `w:tblGrid`, or null. */
export function tblGridWidths(tbl: Element): number[] | null {
  const grid = child(tbl, 'w:tblGrid');
  if (!grid) return null;
  const columns = elementKids(grid).filter((el) => el.tagName === 'w:gridCol');
  if (columns.length === 0) return null;
  const widths: number[] = [];
  for (const column of columns) {
    const w = wholeNumber(column, 'w:w');
    if (w === null || w < 0) return null;
    widths.push(w);
  }
  return widths;
}

export function readTableGrid(tbl: Element): TableGrid {
  const rows: GridRow[] = [];
  let columns = 0;
  tableRows(tbl).forEach((tr, rowIndex) => {
    const trPr = child(tr, 'w:trPr');
    const before = Math.max(0, wholeNumber(trPr && child(trPr, 'w:gridBefore'), 'w:val') ?? 0);
    const after = Math.max(0, wholeNumber(trPr && child(trPr, 'w:gridAfter'), 'w:val') ?? 0);
    let position = before;
    const cells: GridCell[] = [];
    for (const tc of rowCells(tr)) {
      const tcPr = child(tc, 'w:tcPr');
      const declared = wholeNumber(tcPr && child(tcPr, 'w:gridSpan'), 'w:val');
      const span = declared !== null && declared >= 1 ? declared : 1;
      cells.push({ tc, row: rowIndex, col: position, span, vMerge: mergeState(tcPr, 'w:vMerge'), hMerge: mergeState(tcPr, 'w:hMerge') });
      position += span;
    }
    rows.push({ tr, before, after, cells, end: position });
    columns = Math.max(columns, position + after);
  });
  const widths = tblGridWidths(tbl);
  return { tbl, rows, columns: Math.max(columns, widths?.length ?? 0), widths };
}

/** The cell of a row that covers a grid column, or undefined when the column is empty in that row. */
export function cellCovering(row: GridRow, col: number): GridCell | undefined {
  return row.cells.find((cell) => col >= cell.col && col < cell.col + cell.span);
}

/** The cell that starts the vertical merge a cell belongs to (the cell itself when it is not merged downwards). */
export function mergeStart(grid: TableGrid, cell: GridCell): GridCell {
  let current = cell;
  while (current.vMerge === 'continue' && current.row > 0) {
    const above = cellCovering(grid.rows[current.row - 1], current.col);
    if (!above) break;
    current = above;
  }
  return current;
}

/** How many rows the vertical merge that starts at `start` covers (1 for a cell that is not merged downwards). */
export function mergeRows(grid: TableGrid, start: GridCell): number {
  let count = 1;
  for (let r = start.row + 1; r < grid.rows.length; r++) {
    const below = cellCovering(grid.rows[r], start.col);
    if (!below || below.vMerge !== 'continue' || below.col !== start.col) break;
    count += 1;
  }
  return count;
}

/** The cell a user sees at a position: the start of the merge that covers it. */
export function visibleCell(grid: TableGrid, row: number, col: number): GridCell | undefined {
  const cell = grid.rows[row] ? cellCovering(grid.rows[row], col) : undefined;
  return cell ? mergeStart(grid, cell) : undefined;
}

/**
 * The width of each grid column in twips. Missing entries (a table without `w:tblGrid`, or rows wider than it) take
 * the average of the known ones, so a position can always be measured.
 */
export function columnWidths(grid: TableGrid): number[] {
  const known = grid.widths ?? [];
  const average = known.length ? Math.round(known.reduce((sum, w) => sum + w, 0) / known.length) : 2000;
  return Array.from({ length: grid.columns }, (_, i) => known[i] ?? average);
}

/** The paragraph that names a table: the first paragraph of its first cell, not one of a table inside that cell. */
export function namingParagraph(tbl: Element): Element | undefined {
  const first = (holder: Element): Element | undefined => {
    for (const child of Array.from(holder.childNodes) as Element[]) {
      if (child.tagName === 'w:p') return child;
      if (child.tagName === 'w:sdt' || child.tagName === 'w:sdtContent' || child.tagName === 'w:customXml') {
        const inner = first(child);
        if (inner) return inner;
      }
    }
    return undefined;
  };
  const row = tableRows(tbl)[0];
  const cell = row && rowCells(row)[0];
  return cell && first(cell);
}
