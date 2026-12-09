/** Table shapes and table operations shared by the table matrices (plain, merged, gridBefore, nested, content controls). */
export interface Cell {
  t: string;
  span?: number;
  v?: 'restart' | 'continue';
  nested?: boolean;
  wrap?: boolean;
}
export interface Row {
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

export function tableXml(rows: Row[]): string {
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
export const shapes: Record<string, Row[]> = {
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

export type Operation = { name: string; op: Record<string, unknown>; removes?: { row?: number; col?: number } };
export const operations: Operation[] = [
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

