/**
 * Merging and splitting table cells on the table grid, as Word does.
 *
 * Merge: the content of all cells goes into the first cell as paragraphs, in reading order (empty cells add nothing);
 * the first cell takes `gridSpan` and `vMerge`; a range that cuts through a merged cell grows to cover it.
 *
 * Split: `columns` and `rows`. The width of the cell is divided into equal parts; grid columns are added where a new
 * edge does not meet an existing one, and the cells of other rows widen their span, so no other column changes
 * width. Paragraphs are spread over the new columns in order. The legacy `w:hMerge` is turned into `gridSpan` first.
 */
import { toError } from '../errors';
import { createWordElement } from '../ooxml/ns';
import { ensureTableGrid, sortChildrenBySchema, TCPR_CHILD_ORDER } from '../ooxml/schema-order';
import {
  cellCovering, columnWidths, mergeRows, mergeStart, readTableGrid,
  type GridCell, type MergeState, type TableGrid,
} from '../ooxml/table-grid';
import { cellLike, propertiesCopy } from './table-row';

/** A row of more cells than this is refused, as Word refuses it. */
const MAX_CELLS_PER_ROW = 63;
/** A cell narrower than this (1 pt) cannot hold anything. */
const MIN_CELL_TWIPS = 20;

const fail = (message: string, remedy: string): never => {
  throw toError('E_VALIDATION', message, remedy);
};

function kids(el: Element): Element[] {
  return (Array.from(el.childNodes as unknown as Element[])).filter((node) => node.nodeType === 1);
}

function child(el: Element, tag: string): Element | undefined {
  return kids(el).find((node) => node.tagName === tag);
}

/** Removes a row or cell, and the content controls that it leaves empty (up to `stop`, which stays). */
export function removeWithEmptyWrappers(el: Element, stop: Element): void {
  let parent = el.parentNode as Element;
  parent.removeChild(el);
  while (parent !== stop && !kids(parent).some((kid) => kid.tagName !== 'w:sdtPr' && kid.tagName !== 'w:sdtEndPr')) {
    const up = parent.parentNode as Element;
    up.removeChild(parent);
    parent = up;
  }
}

function setProperty(parent: Element, tag: string, attributes: Record<string, string> | null): void {
  const existing = child(parent, tag);
  if (!attributes) {
    if (existing) parent.removeChild(existing);
    return;
  }
  const el = existing ?? createWordElement(parent.ownerDocument!, tag);
  for (const [name, value] of Object.entries(attributes)) el.setAttribute(name, value);
  if (!existing) parent.appendChild(el);
}

/** Sets the width, grid span and vertical merge of a cell; what is not given stays. */
export function setCellLayout(tc: Element, layout: { width?: number; span?: number; vMerge?: MergeState }): void {
  let tcPr = child(tc, 'w:tcPr');
  if (!tcPr) {
    // Nothing to write and nothing to clear: do not leave an empty property element behind.
    if (layout.width === undefined && (layout.span === undefined || layout.span <= 1) && (layout.vMerge === undefined || layout.vMerge === null)) return;
    tcPr = createWordElement(tc.ownerDocument!, 'w:tcPr');
    tc.insertBefore(tcPr, tc.firstChild);
  }
  if (layout.width !== undefined) setProperty(tcPr, 'w:tcW', { 'w:w': String(Math.round(layout.width)), 'w:type': 'dxa' });
  if (layout.span !== undefined) setProperty(tcPr, 'w:gridSpan', layout.span > 1 ? { 'w:val': String(layout.span) } : null);
  if (layout.vMerge !== undefined) {
    setProperty(tcPr, 'w:vMerge', null);
    if (layout.vMerge) setProperty(tcPr, 'w:vMerge', layout.vMerge === 'restart' ? { 'w:val': 'restart' } : {});
  }
  sortChildrenBySchema(tcPr, TCPR_CHILD_ORDER);
}

/** A new empty cell with the formatting of `model` and the given width, span and vertical merge. */
export function cellFrom(model: Element, layout: { width: number; span: number; vMerge?: MergeState }): Element {
  const made = cellLike(model, '');
  const madePr = child(made, 'w:tcPr');
  if (madePr) for (const tag of ['w:hMerge', 'w:vMerge', 'w:gridSpan', 'w:tcW']) setProperty(madePr, tag, null);
  setCellLayout(made, { width: layout.width, span: layout.span, vMerge: layout.vMerge ?? null });
  return made;
}

function content(tc: Element): Element[] {
  return kids(tc).filter((node) => node.tagName !== 'w:tcPr');
}

/** A paragraph that shows nothing and holds nothing: formatting only. */
function isBlankParagraph(p: Element): boolean {
  return kids(p).every(
    (node) =>
      node.tagName === 'w:pPr' ||
      node.tagName === 'w:proofErr' ||
      (node.tagName === 'w:r' &&
        kids(node).every(
          (part) => part.tagName === 'w:rPr' || part.tagName === 'w:lastRenderedPageBreak' || (part.tagName === 'w:t' && !part.textContent),
        )),
  );
}

/** A cell with one blank paragraph: it adds nothing when merged. */
function isEmptyCell(tc: Element): boolean {
  const body = content(tc);
  return body.length === 1 && body[0].tagName === 'w:p' && isBlankParagraph(body[0]);
}

function blankParagraph(tc: Element): Element {
  return createWordElement(tc.ownerDocument!, 'w:p');
}

/** A cell must end with a paragraph. */
function endWithParagraph(tc: Element): void {
  const body = content(tc);
  if (body.length === 0 || body[body.length - 1].tagName !== 'w:p') tc.appendChild(blankParagraph(tc));
}

function moveContent(from: Element, to: Element): void {
  for (const node of content(from)) to.appendChild(node);
}

function dxaWidth(tc: Element): number | null {
  const tcPr = child(tc, 'w:tcPr');
  const tcW = tcPr && child(tcPr, 'w:tcW');
  if (!tcW || (tcW.getAttribute('w:type') ?? 'dxa') !== 'dxa') return null;
  const value = Number(tcW.getAttribute('w:w'));
  return Number.isFinite(value) ? value : null;
}

/**
 * Turns the legacy horizontal merge (`w:hMerge` restart and continue cells) into one cell with `gridSpan`, which is
 * what Word writes. Content of the continued cells joins the first cell; a continue cell without a restart becomes
 * a plain cell. Returns whether anything changed.
 */
export function convertLegacyMerges(tbl: Element): boolean {
  const grid = readTableGrid(tbl);
  let changed = false;
  for (const row of grid.rows) {
    const cells = row.cells;
    for (let i = 0; i < cells.length; i++) {
      const lead = cells[i];
      if (lead.hMerge === null) continue;
      changed = true;
      const leadPr = child(lead.tc, 'w:tcPr')!;
      if (lead.hMerge === 'continue') {
        setProperty(leadPr, 'w:hMerge', null);
        continue;
      }
      let span = lead.span;
      const widths = [dxaWidth(lead.tc)];
      let next = i + 1;
      while (next < cells.length && cells[next].hMerge === 'continue') {
        const covered = cells[next];
        span += covered.span;
        widths.push(dxaWidth(covered.tc));
        if (!isEmptyCell(covered.tc)) {
          if (isEmptyCell(lead.tc)) for (const node of content(lead.tc)) lead.tc.removeChild(node);
          moveContent(covered.tc, lead.tc);
          endWithParagraph(lead.tc);
        }
        removeWithEmptyWrappers(covered.tc, row.tr);
        next += 1;
      }
      setProperty(leadPr, 'w:hMerge', null);
      setCellLayout(lead.tc, { span, ...(widths.every((w) => w !== null) ? { width: widths.reduce((sum, w) => sum + (w as number), 0) } : {}) });
      i = next - 1;
    }
  }
  return changed;
}

/**
 * What Word tidies after a merge: a row whose every cell continues the cell above is removed, a merge that no longer
 * continues into a row is dropped, and grid columns that no cell edge uses any more are joined with their neighbour.
 */
function tidyAfterMerge(tbl: Element, firstRow: number, lastRow: number): void {
  let grid = readTableGrid(tbl);
  for (let r = lastRow; r > firstRow; r--) {
    const row = grid.rows[r];
    if (row.cells.length > 0 && row.cells.every((cell) => cell.vMerge === 'continue')) removeWithEmptyWrappers(row.tr, tbl);
  }
  grid = readTableGrid(tbl);
  for (const row of grid.rows) {
    for (const cell of row.cells) {
      if (cell.vMerge === 'restart' && mergeRows(grid, cell) === 1) setCellLayout(cell.tc, { vMerge: null });
    }
  }
  grid = readTableGrid(tbl);
  const widths = columnWidths(grid);
  const used = new Set<number>([0, grid.columns]);
  for (const row of grid.rows) {
    for (const cell of row.cells) {
      used.add(cell.col);
      used.add(cell.col + cell.span);
    }
    used.add(row.end + row.after);
  }
  const edges = [...used].filter((edge) => edge <= grid.columns).sort((a, b) => a - b);
  if (edges.length - 1 === grid.columns) return;
  const joined = edges.slice(1).map((edge, i) => widths.slice(edges[i], edge).reduce((sum, w) => sum + w, 0));
  const expand = Array.from({ length: grid.columns }, () => 1);
  edges.slice(1).forEach((edge, i) => {
    for (let col = edges[i]; col < edge; col++) expand[col] = col === edges[i] ? 1 : 0;
  });
  remapGrid(grid, expand, joined);
}

export interface MergeRange {
  /** Rows and columns from 0, both ends included. */
  top: number;
  left: number;
  bottom: number;
  right: number;
}

/** Grows the range until it cuts through no merged cell. */
function expandRange(grid: TableGrid, range: MergeRange): MergeRange {
  let { top, left, bottom, right } = range;
  for (let changed = true; changed; ) {
    changed = false;
    for (let r = top; r <= bottom; r++) {
      for (const cell of grid.rows[r].cells) {
        if (cell.col + cell.span <= left || cell.col > right) continue;
        if (cell.col < left) { left = cell.col; changed = true; }
        if (cell.col + cell.span - 1 > right) { right = cell.col + cell.span - 1; changed = true; }
        const start = mergeStart(grid, cell);
        const last = start.row + mergeRows(grid, start) - 1;
        if (start.row < top) { top = start.row; changed = true; }
        if (last > bottom) { bottom = last; changed = true; }
      }
    }
  }
  return { top, left, bottom, right };
}

/**
 * Merges the cells of a range into one, as Word does. Returns the range actually merged, which is larger than the
 * one asked for when that cut through a merged cell.
 */
export function mergeCellRange(tbl: Element, asked: MergeRange): MergeRange {
  convertLegacyMerges(tbl);
  ensureTableGrid(tbl);
  const grid = readTableGrid(tbl);
  const range = expandRange(grid, asked);
  const { top, left, bottom, right } = range;
  if (top === bottom && left === right) {
    return fail('mergeCells range is one cell, so there is nothing to merge', 'pass a range of at least two cells (fromRow, fromCol, toRow, toCol, counting from 1)');
  }
  for (let r = top; r <= bottom; r++) {
    for (let col = left; col <= right; col++) {
      if (!cellCovering(grid.rows[r], col)) {
        return fail(
          `mergeCells range reaches grid column ${col + 1} in row ${r + 1}, which that row does not have`,
          'merge a range of cells that exist in every row it covers',
        );
      }
    }
  }
  const widths = columnWidths(grid);
  const total = widths.slice(left, right + 1).reduce((sum, w) => sum + w, 0);
  const span = right - left + 1;
  const height = bottom - top + 1;

  // The cells of the range in reading order; a cell that continues a merge from above holds nothing.
  const inRange: GridCell[][] = [];
  for (let r = top; r <= bottom; r++) {
    inRange.push(grid.rows[r].cells.filter((cell) => cell.col >= left && cell.col + cell.span - 1 <= right));
  }
  const target = inRange[0][0];
  const sources = inRange.flat().filter((cell) => cell !== target && cell.vMerge !== 'continue' && !isEmptyCell(cell.tc));
  if (sources.length > 0 && isEmptyCell(target.tc)) for (const node of content(target.tc)) target.tc.removeChild(node);
  for (const source of sources) moveContent(source.tc, target.tc);
  endWithParagraph(target.tc);

  // A table whose cells carry no width takes it from the grid: one cell with a width among them makes Word lay the row out unevenly.
  const widthOf = (tc: Element): { width?: number } => {
    const tcPr = child(tc, 'w:tcPr');
    return tcPr && child(tcPr, 'w:tcW') ? { width: total } : {};
  };
  inRange.forEach((cells, index) => {
    const row = grid.rows[top + index];
    const [first, ...rest] = cells;
    if (index === 0) {
      setCellLayout(target.tc, { ...widthOf(target.tc), span, vMerge: height > 1 ? 'restart' : null });
    } else {
      // The leftmost cell of the range stays as the continuation of the merge; its content moved to the target.
      endWithParagraph(first.tc);
      setCellLayout(first.tc, { ...widthOf(first.tc), span, vMerge: 'continue' });
    }
    for (const cell of rest) removeWithEmptyWrappers(cell.tc, row.tr);
  });
  tidyAfterMerge(tbl, top, bottom);
  return range;
}

export interface SplitRequest {
  /** The position of the cell, from 0. Any grid column the cell covers names it. */
  row: number;
  col: number;
  columns?: number;
  rows?: number;
}

function count(name: string, value: unknown): number | undefined {
  if (value === undefined || value === null) return undefined;
  if (typeof value !== 'number' || !Number.isInteger(value) || value < 1) {
    return fail(`splitCell ${name} must be a whole number of 1 or more (got ${JSON.stringify(value)})`, `pass ${name} as a whole number from 1`);
  }
  return value;
}

const divisors = (n: number): number[] => Array.from({ length: n - 1 }, (_, i) => i + 2).filter((d) => n % d === 0);

/** Adds the grid columns that new cell edges need, and widens the spans of the cells that cross them. */
function remapGrid(grid: TableGrid, expand: number[], newWidths: number[]): void {
  const tblGrid = child(grid.tbl, 'w:tblGrid')!;
  const old = kids(tblGrid).filter((node) => node.tagName === 'w:gridCol');
  const anchor = old[old.length - 1].nextSibling;
  for (const col of old) tblGrid.removeChild(col);
  for (const width of newWidths) {
    const col = createWordElement(tblGrid.ownerDocument!, 'w:gridCol');
    col.setAttribute('w:w', String(width));
    tblGrid.insertBefore(col, anchor);
  }
  const sum = (from: number, length: number): number => {
    let total = 0;
    for (let i = from; i < from + length; i++) total += expand[i] ?? 1;
    return total;
  };
  for (const row of grid.rows) {
    for (const cell of row.cells) {
      const span = sum(cell.col, cell.span);
      if (span !== cell.span) setCellLayout(cell.tc, { span });
    }
    const trPr = child(row.tr, 'w:trPr');
    const before = trPr && child(trPr, 'w:gridBefore');
    if (before) before.setAttribute('w:val', String(sum(0, row.before)));
    const after = trPr && child(trPr, 'w:gridAfter');
    if (after) after.setAttribute('w:val', String(sum(row.end, row.after)));
  }
}

/** The paragraphs of a cell, each with the blocks that follow it, as units to spread over new cells. */
function paragraphGroups(tc: Element): Element[][] {
  const groups: Element[][] = [];
  for (const node of content(tc)) {
    if (node.tagName === 'w:p' || groups.length === 0) groups.push([node]);
    else groups[groups.length - 1].push(node);
  }
  return groups;
}

/**
 * Splits a cell into `columns` columns and `rows` rows, as Word's Split Cells does. Without counts a merged cell is
 * unmerged and a plain cell becomes two columns. A request that changes nothing is refused.
 */
export function splitTableCell(tbl: Element, request: SplitRequest): void {
  convertLegacyMerges(tbl);
  ensureTableGrid(tbl);
  let grid = readTableGrid(tbl);
  const where = grid.rows[request.row];
  const hit = where ? cellCovering(where, request.col) : undefined;
  if (!hit) {
    return fail(
      `splitCell cannot find a cell at row ${request.row + 1}, column ${request.col + 1}`,
      `pass rowIndex in [1, ${grid.rows.length}] and colIndex in [1, ${grid.columns}] of a cell the table has`,
    );
  }
  const start = mergeStart(grid, hit);
  const height = mergeRows(grid, start);
  const span = start.span;
  const asked = { columns: count('columns', request.columns), rows: count('rows', request.rows) };
  let columns: number;
  let rowCount: number;
  if (asked.columns === undefined && asked.rows === undefined) {
    [columns, rowCount] = span > 1 || height > 1 ? [span, height] : [2, 1];
  } else {
    [columns, rowCount] = [asked.columns ?? 1, asked.rows ?? 1];
  }
  if (columns === 1 && rowCount === 1) {
    return fail('splitCell has nothing to do: columns and rows are both 1', 'pass columns or rows of 2 or more');
  }
  if (rowCount > 1 && height > 1 && height % rowCount !== 0) {
    return fail(
      `splitCell rows ${rowCount} does not divide the ${height} rows this cell is merged over`,
      `use rows ${divisors(height).join(', ')} (the cell is merged over ${height} rows)`,
    );
  }

  const widths = columnWidths(grid);
  if (widths.some((w) => w <= 0)) {
    return fail('splitCell cannot divide a table whose grid has a column of no width', 'give every column a width (setColumnWidths) and retry');
  }
  const positions = [0];
  for (const w of widths) positions.push(positions[positions.length - 1] + w);
  const edges = [positions[start.col]];
  for (let j = 1; j < columns; j++) edges.push(positions[start.col] + Math.round(((positions[start.col + span] - positions[start.col]) * j) / columns));
  edges.push(positions[start.col + span]);
  if (edges.some((edge, i) => i > 0 && edge - edges[i - 1] < MIN_CELL_TWIPS)) {
    return fail(
      `splitCell into ${columns} columns would make a cell narrower than 1 pt (the cell is ${edges[edges.length - 1] - edges[0]} twips wide)`,
      'split into fewer columns, or widen the column first',
    );
  }
  const rowsOfBlock = Array.from({ length: height }, (_, i) => grid.rows[start.row + i]);
  const addedRows = height === 1 ? rowCount - 1 : 0;
  for (const row of rowsOfBlock) {
    if (row.cells.length - 1 + columns > MAX_CELLS_PER_ROW) {
      return fail(`splitCell would make a row of more than ${MAX_CELLS_PER_ROW} cells (row ${row.cells[0].row + 1} would have ${row.cells.length - 1 + columns})`, `split into at most ${MAX_CELLS_PER_ROW - row.cells.length + 1} columns`);
    }
  }

  // New edges become grid columns; the cells of other rows widen their span over them.
  const bounds = [...new Set([...positions, ...edges])].sort((a, b) => a - b);
  const indexOf = new Map(bounds.map((bound, i) => [bound, i] as const));
  const expand = widths.map((_, i) => (indexOf.get(positions[i + 1]) as number) - (indexOf.get(positions[i]) as number));
  if (bounds.length - 1 !== widths.length) {
    remapGrid(grid, expand, bounds.slice(1).map((bound, i) => bound - bounds[i]));
    grid = readTableGrid(tbl);
  }
  const pieceSpans = edges.slice(1).map((edge, j) => (indexOf.get(edge) as number) - (indexOf.get(edges[j]) as number));
  const pieceWidths = edges.slice(1).map((edge, j) => edge - edges[j]);
  const startCol = indexOf.get(edges[0]) as number;

  const stateOf = (i: number): MergeState => {
    if (height === 1) return null;
    if (rowCount === 1) return i === 0 ? 'restart' : 'continue';
    const size = height / rowCount;
    return size === 1 ? null : i % size === 0 ? 'restart' : 'continue';
  };

  // The pieces of each row of the block: the cell stays as the first piece, the others are new.
  const pieces: Element[][] = [];
  for (let i = 0; i < height; i++) {
    const original = cellCovering(grid.rows[start.row + i], startCol)!.tc;
    const row = [original];
    for (let j = 1; j < columns; j++) {
      const made = cellFrom(original, { width: pieceWidths[j], span: pieceSpans[j], vMerge: stateOf(i) });
      row[j - 1].parentNode!.insertBefore(made, row[j - 1].nextSibling);
      row.push(made);
    }
    setCellLayout(row[0], { width: pieceWidths[0], span: pieceSpans[0], vMerge: stateOf(i) });
    pieces.push(row);
  }

  // Paragraphs go over the new columns in order, n / k each, the first n mod k cells one more; all stay in the top row.
  if (columns > 1) {
    const groups = paragraphGroups(pieces[0][0]);
    const base = Math.floor(groups.length / columns);
    const extra = groups.length % columns;
    let at = base + (extra > 0 ? 1 : 0);
    for (let j = 1; j < columns; j++) {
      const take = base + (j < extra ? 1 : 0);
      if (take > 0) {
        for (const node of content(pieces[0][j])) pieces[0][j].removeChild(node);
        for (const group of groups.slice(at, at + take)) for (const node of group) pieces[0][j].appendChild(node);
        endWithParagraph(pieces[0][j]);
      }
      at += take;
    }
    endWithParagraph(pieces[0][0]);
  }

  // A cell of one row that becomes several rows: new rows follow, and the other cells of the row merge down.
  if (addedRows > 0) {
    const current = columnWidths(grid);
    const row = grid.rows[start.row];
    for (const cell of row.cells) {
      if (cell.tc === pieces[0][0]) continue;
      if (cell.vMerge === null) setCellLayout(cell.tc, { vMerge: 'restart' });
    }
    let after = row.tr;
    for (let q = 0; q < addedRows; q++) {
      const tr = createWordElement(tbl.ownerDocument!, 'w:tr');
      for (const part of kids(row.tr)) {
        if (part.tagName !== 'w:tblPrEx' && part.tagName !== 'w:trPr') continue;
        const copy = propertiesCopy(part);
        const header = child(copy, 'w:tblHeader');
        if (header) copy.removeChild(header);
        tr.appendChild(copy);
      }
      for (const cell of row.cells) {
        if (cell.tc === pieces[0][0]) {
          pieces[0].forEach((piece, j) => tr.appendChild(cellFrom(piece, { width: pieceWidths[j], span: pieceSpans[j] })));
        } else {
          tr.appendChild(cellFrom(cell.tc, { width: dxaWidth(cell.tc) ?? current.slice(cell.col, cell.col + cell.span).reduce((sum, w) => sum + w, 0), span: cell.span, vMerge: 'continue' }));
        }
      }
      after.parentNode!.insertBefore(tr, after.nextSibling);
      after = tr;
    }
  }
}

/**
 * Deletes row `index` (from 0). A cell that starts a vertical merge hands its text and the start of the merge to the
 * cell below it, so no text is lost (Word deletes the text); a merge left with one row becomes a plain cell.
 */
export function deleteTableRow(tbl: Element, index: number): void {
  const grid = readTableGrid(tbl);
  const row = grid.rows[index];
  const next = grid.rows[index + 1];
  for (const cell of row.cells) {
    if (cell.vMerge !== 'restart' || !next) continue;
    const below = cellCovering(next, cell.col);
    if (!below || below.vMerge !== 'continue') continue;
    const target = child(below.tc, 'w:p');
    if (!isEmptyCell(cell.tc)) {
      if (isEmptyCell(below.tc) && target) below.tc.removeChild(target);
      moveContent(cell.tc, below.tc);
      endWithParagraph(below.tc);
    }
    setCellLayout(below.tc, { vMerge: 'restart' });
  }
  removeWithEmptyWrappers(row.tr, tbl);
  const after = readTableGrid(tbl);
  for (const r of after.rows) {
    for (const cell of r.cells) {
      if (cell.vMerge === 'restart' && mergeRows(after, cell) === 1) setCellLayout(cell.tc, { vMerge: null });
    }
  }
}
