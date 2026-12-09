/**
 * Every table operation on every kind of table: after each one, every row still covers exactly the grid, a vertical
 * merge still starts somewhere, no text outside the deleted row or column is lost, and the file is valid.
 * A refused operation leaves the table as it was.
 */
import { describe, expect, it } from 'vitest';
import { DocxParser, OperationEngine, validateDocxBuffer } from '@attentionform/astra-engine';
import { readTableGrid } from '../../packages/engine/src/ooxml/table-grid';
import { makeDocx } from '../helpers/make-docx';

interface Cell {
  t: string;
  span?: number;
  v?: 'restart' | 'continue';
  nested?: boolean;
  wrap?: boolean;
}
interface Row {
  cells: Cell[];
  before?: number;
  wrap?: boolean;
}

const W = 2000;
const GRID = 4;

function paragraph(t: string) {
  return `<w:p>${t ? `<w:r><w:t>${t}</w:t></w:r>` : ''}</w:p>`;
}

function cellXml(c: Cell, col: number): string {
  const span = c.span ?? 1;
  const pr = `<w:tcPr><w:tcW w:w="${W * span}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}${c.v ? `<w:vMerge${c.v === 'restart' ? ' w:val="restart"' : ''}/>` : ''}</w:tcPr>`;
  const nested = c.nested
    ? `<w:tbl><w:tblPr><w:tblW w:w="1800" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="900"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="900" w:type="dxa"/></w:tcPr>${paragraph('NEST1')}</w:tc><w:tc><w:tcPr><w:tcW w:w="900" w:type="dxa"/></w:tcPr>${paragraph('NEST2')}</w:tc></w:tr></w:tbl><w:p/>`
    : '';
  const tc = `<w:tc>${pr}${paragraph(c.t)}${nested}</w:tc>`;
  void col;
  return c.wrap ? `<w:sdt><w:sdtPr><w:id w:val="${100 + col}"/></w:sdtPr><w:sdtContent>${tc}</w:sdtContent></w:sdt>` : tc;
}

function tableXml(rows: Row[]): string {
  let xml = `<w:tbl><w:tblPr><w:tblW w:w="${W * GRID}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${`<w:gridCol w:w="${W}"/>`.repeat(GRID)}</w:tblGrid>`;
  rows.forEach((row, r) => {
    let col = row.before ?? 0;
    const trPr = row.before ? `<w:trPr><w:gridBefore w:val="${row.before}"/><w:wBefore w:w="${W * row.before}" w:type="dxa"/></w:trPr>` : '';
    const tr = `<w:tr>${trPr}${row.cells
      .map((c) => {
        const out = cellXml(c, col);
        col += c.span ?? 1;
        return out;
      })
      .join('')}</w:tr>`;
    xml += row.wrap ? `<w:sdt><w:sdtPr><w:id w:val="${200 + r}"/></w:sdtPr><w:sdtContent>${tr}</w:sdtContent></w:sdt>` : tr;
  });
  return `${xml}</w:tbl><w:p/>`;
}

/** Four columns by four rows of cells named R<row>C<column>, with the given cells replaced. */
function layout(change: (r: number, c: number) => Partial<Cell> | undefined, rowChange?: (r: number) => Partial<Row>): Row[] {
  return Array.from({ length: 4 }, (_, r) => {
    const cells: Cell[] = [];
    for (let c = 0; c < GRID; ) {
      const custom = change(r, c) ?? {};
      if ('t' in custom && custom.t === '__skip__') {
        c += 1;
        continue;
      }
      const cell: Cell = { t: `R${r + 1}C${c + 1}`, ...custom };
      cells.push(cell);
      c += cell.span ?? 1;
    }
    return { cells, ...(rowChange?.(r) ?? {}) };
  });
}

const SKIP = { t: '__skip__' };
const shapes: Record<string, Row[]> = {
  plain: layout(() => undefined),
  'header merge': layout((r, c) => (r === 0 && c === 0 ? { span: 4 } : r === 0 ? SKIP : undefined)),
  'vertical merge': layout((r, c) => (c === 1 && r === 1 ? { v: 'restart' } : c === 1 && r === 2 ? { t: '', v: 'continue' } : undefined)),
  'block merge': layout((r, c) =>
    r === 1 && c === 1 ? { span: 2, v: 'restart' } : r === 1 && c === 2 ? SKIP : r === 2 && c === 1 ? { span: 2, t: '', v: 'continue' } : r === 2 && c === 2 ? SKIP : undefined,
  ),
  'empty grid column before a row': layout(
    (r, c) => (r === 2 && c === 0 ? SKIP : undefined),
    (r) => (r === 2 ? { before: 1 } : {}),
  ),
  'nested table': layout((r, c) => (r === 1 && c === 1 ? { nested: true } : undefined)),
  'content controls': layout(
    (r, c) => (r === 0 && c === 0 ? { wrap: true } : r === 3 && c === 2 ? { wrap: true } : undefined),
    (r) => (r === 1 ? { wrap: true } : {}),
  ),
};

type Operation = { name: string; op: Record<string, unknown>; removes?: { row?: number; col?: number } };
const operations: Operation[] = [
  { name: 'mergeCells', op: { operation: 'mergeCells', fromRow: 2, fromCol: 1, toRow: 3, toCol: 2 } },
  { name: 'mergeCells (a row)', op: { operation: 'mergeCells', fromRow: 4, fromCol: 1, toRow: 4, toCol: 3 } },
  { name: 'splitCell', op: { operation: 'splitCell', rowIndex: 1, colIndex: 1, columns: 2 } },
  { name: 'splitCell (rows)', op: { operation: 'splitCell', rowIndex: 2, colIndex: 2, rows: 2 } },
  { name: 'addRow', op: { operation: 'addRow', afterIndex: 2 } },
  { name: 'deleteRow', op: { operation: 'deleteRow', index: 2 }, removes: { row: 2 } },
  { name: 'addColumn', op: { operation: 'addColumn', afterIndex: 2 } },
  { name: 'addColumn (end)', op: { operation: 'addColumn', afterIndex: 4, width: 1500 } },
  { name: 'deleteColumn', op: { operation: 'deleteColumn', index: 2 }, removes: { col: 2 } },
  { name: 'setColumnWidths', op: { operation: 'setColumnWidths', widths: [1000, 2000, 3000, 4000] } },
  { name: 'setColumnWidth', op: { operation: 'setColumnWidth', colIndex: 2, width: 3500 } },
];

const tokensOf = (xml: string) => new Set(xml.match(/(R\d+C\d+|NEST\d)(?=<\/w:t>)/g) ?? []);

describe.each(Object.entries(shapes))('%s', (label, rows) => {
  it.each(operations)('$name keeps the table whole', async ({ op, removes }) => {
    const parser = new DocxParser(makeDocx({ body: tableXml(rows) }));
    const ast = await parser.getAST();
    const node = ast.sections[0].nodes.find((n) => n.type === 'table')!;
    const xmlBefore = parser.readDocumentXml();
    const before = tokensOf(xmlBefore);
    const result = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'table', target: node.id, ...op }] as never });
    const xml = parser.readDocumentXml();
    // The plain table accepts everything, so the checks below are not run on refusals only.
    if (label === 'plain') expect(result.success, JSON.stringify(result.errors)).toBe(true);

    const table = ast.sections[0].nodes.find((n) => n.type === 'table')!.xml as Element;
    const grid = readTableGrid(table);
    for (const row of grid.rows) {
      const covered = row.before + row.cells.reduce((sum, c) => sum + c.span, 0) + row.after;
      expect(covered, `row ${row.cells[0]?.row + 1} covers ${covered} of ${grid.columns} grid columns`).toBe(grid.columns);
    }
    for (const row of grid.rows) {
      for (const c of row.cells) {
        if (c.vMerge !== 'continue') continue;
        const above = grid.rows[c.row - 1]?.cells.find((x) => x.col === c.col);
        expect(above, `vertical merge at row ${c.row + 1} column ${c.col + 1} has nothing above it`).toBeDefined();
        expect(above!.span).toBe(c.span);
      }
    }
    const after = tokensOf(xml);
    for (const token of before) {
      const home = homeOf(rows, token);
      // Deleting a row or a column takes the plain cells in it; a merged cell that only crosses it keeps its text.
      if (removes?.row !== undefined && home.row === removes.row && home.span === 1) continue;
      if (removes?.col !== undefined && home.col === removes.col && home.span === 1) continue;
      expect(after.has(token), `${token} was lost${result.success ? '' : ' by a refused operation'}`).toBe(true);
    }
    if (!result.success) expect(xml).toBe(xmlBefore);
    expect((await validateDocxBuffer(parser.rezip())).errors).toEqual([]);
  });
});

/** The row, first column and span (1-based) of the cell that holds `token` in the layout. */
function homeOf(rows: Row[], token: string): { row: number; col: number; span: number } {
  for (let r = 0; r < rows.length; r++) {
    let col = rows[r].before ?? 0;
    for (const cell of rows[r].cells) {
      const text = cell.nested ? [cell.t, 'NEST1', 'NEST2'] : [cell.t];
      if (text.includes(token)) return { row: r + 1, col: col + 1, span: cell.span ?? 1 };
      col += cell.span ?? 1;
    }
  }
  throw new Error(`no cell holds ${token}`);
}
