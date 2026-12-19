/**
 * Merge and split on the shapes the Word comparison does not cover: content controls, the legacy horizontal merge,
 * nested tables, ids, formatting, the limit of cells in a row, and rows that start after empty grid columns.
 */
import { describe, expect, it } from 'vitest';
import { DocxParser, OperationEngine, validateDocxBuffer } from '@attentionform/astra-engine';
import { makeDocx } from '../helpers/make-docx';
import { canonical, show, tableXml } from '../helpers/table-oracle-shapes.mjs';

const tc = (text: string, tcPr = '', extra = '') => `<w:tc><w:tcPr>${tcPr}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p>${extra}</w:tc>`;
const w = (n: number) => `<w:tcW w:w="${n}" w:type="dxa"/>`;
const table = (grid: number[], rows: string, props = '') =>
  `<w:tbl><w:tblPr><w:tblW w:w="${grid.reduce((a, b) => a + b, 0)}" w:type="dxa"/>${props}</w:tblPr><w:tblGrid>${grid.map((g) => `<w:gridCol w:w="${g}"/>`).join('')}</w:tblGrid>${rows}</w:tbl><w:p/>`;

async function open(body: string) {
  const parser = new DocxParser(makeDocx({ body }));
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const id = ast.sections[0].nodes.find((n) => n.type === 'table')!.id;
  const run = (op: Record<string, unknown>) => engine.executeBatch({ operations: [{ action: 'table', target: id, ...op }] as never });
  return { parser, run, xml: () => parser.readDocumentXml(), shape: () => canonical(parser.readDocumentXml()) };
}

const valid = async (d: { parser: DocxParser }) => expect((await validateDocxBuffer(d.parser.rezip())).errors).toEqual([]);

describe('content controls', () => {
  const sdt = (inner: string) => `<w:sdt><w:sdtPr><w:id w:val="9"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;

  it('merge: a cell in a content control is the first cell, the cell after it is merged into it', async () => {
    const row = (a: string, b: string, c: string) => `<w:tr>${a}${tc(b, w(2000))}${tc(c, w(2000))}</w:tr>`;
    const d = await open(table([2000, 2000, 2000], row(sdt(tc('A', w(2000))), 'B', 'C') + row(tc('D', w(2000)), 'E', 'F')));
    const out = await d.run({ operation: 'mergeCells', fromRow: 1, fromCol: 1, toRow: 1, toCol: 2 });
    expect(out.success, JSON.stringify(out.errors)).toBe(true);
    expect(d.shape()!.rows[0].map((c) => [c.t, c.s])).toEqual([['A¶B', 2], ['C', 1]]);
    await valid(d);
  });

  it('merge: a cell merged away that sits in a content control takes the content control with it', async () => {
    const d = await open(table([2000, 2000], `<w:tr>${tc('A', w(2000))}${sdt(tc('B', w(2000)))}</w:tr>`));
    expect((await d.run({ operation: 'mergeCells', fromRow: 1, fromCol: 1, toRow: 1, toCol: 2 })).success).toBe(true);
    expect(d.xml()).not.toContain('<w:sdt>');
    expect(d.shape()!.rows[0]).toHaveLength(1);
    await valid(d);
  });

  it('split: the pieces of a cell in a content control stay beside it', async () => {
    const d = await open(table([4000, 2000], `<w:tr>${sdt(tc('A', w(4000)))}${tc('B', w(2000))}</w:tr>`));
    expect((await d.run({ operation: 'splitCell', rowIndex: 1, colIndex: 1, columns: 2 })).success).toBe(true);
    expect(d.shape()!.rows[0].map((c) => [c.t, c.s, c.w])).toEqual([['A', 1, 2000], ['', 1, 2000], ['B', 1, 2000]]);
    await valid(d);
  });

  it('a row in a content control can be merged and split like any row', async () => {
    const d = await open(table([2000, 2000], `<w:tr>${tc('A', w(2000))}${tc('B', w(2000))}</w:tr>${sdt(`<w:tr>${tc('C', w(2000))}${tc('D', w(2000))}</w:tr>`)}`));
    expect((await d.run({ operation: 'mergeCells', fromRow: 2, fromCol: 1, toRow: 2, toCol: 2 })).success).toBe(true);
    expect(d.shape()!.rows[1].map((c) => [c.t, c.s])).toEqual([['C¶D', 2]]);
    expect((await d.run({ operation: 'splitCell', rowIndex: 2, colIndex: 1 })).success).toBe(true);
    expect(d.shape()!.rows[1].map((c) => [c.t, c.s])).toEqual([['C', 1], ['D', 1]]);
    await valid(d);
  });
});

describe('the legacy horizontal merge', () => {
  const legacy = table(
    [2000, 2000, 2000],
    `<w:tr>${tc('A', w(2000))}${tc('B', w(2000))}${tc('C', w(2000))}</w:tr>` +
      `<w:tr>${tc('Head', w(2000) + '<w:hMerge w:val="restart"/>')}${tc('', w(2000) + '<w:hMerge w:val="continue"/>')}${tc('Tail', w(2000))}</w:tr>`,
  );

  it('splitCell turns it into a span first, then splits the cell', async () => {
    const d = await open(legacy);
    expect((await d.run({ operation: 'splitCell', rowIndex: 2, colIndex: 1 })).success).toBe(true);
    expect(d.xml()).not.toContain('hMerge');
    expect(d.shape()!.rows[1].map((c) => [c.t, c.c, c.s])).toEqual([['Head', 0, 1], ['', 1, 1], ['Tail', 2, 1]]);
    await valid(d);
  });

  it('mergeCells on a range that includes it writes gridSpan, not hMerge', async () => {
    const d = await open(legacy);
    expect((await d.run({ operation: 'mergeCells', fromRow: 1, fromCol: 1, toRow: 2, toCol: 2 })).success).toBe(true);
    expect(d.xml()).not.toContain('hMerge');
    // Nothing uses the edge between the first two columns any more, so Word joins them: one column, 4000 wide.
    expect(d.shape()!.rows[0][0]).toMatchObject({ t: 'A¶B¶Head', s: 1, w: 4000, v: 'restart' });
    expect(d.shape()!.grid).toEqual([4000, 2000]);
    await valid(d);
  });

  it('text in a continued cell is kept, joined to the first cell', async () => {
    const d = await open(
      table([2000, 2000], `<w:tr>${tc('Head', w(2000) + '<w:hMerge w:val="restart"/>')}${tc('Hidden', w(2000) + '<w:hMerge w:val="continue"/>')}</w:tr><w:tr>${tc('x', w(2000))}${tc('y', w(2000))}</w:tr>`),
    );
    expect((await d.run({ operation: 'mergeCells', fromRow: 2, fromCol: 1, toRow: 2, toCol: 2 })).success).toBe(true);
    expect(d.shape()!.rows[0][0].t).toBe('Head¶Hidden');
  });
});

describe('content that moves', () => {
  it('a nested table moves into the merged cell whole, and the cell still ends with a paragraph', async () => {
    const nested = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>inner</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    const d = await open(table([3000, 3000], `<w:tr><w:tc><w:tcPr>${w(3000)}</w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:tcPr>${w(3000)}</w:tcPr>${nested}<w:p/></w:tc></w:tr>`));
    expect((await d.run({ operation: 'mergeCells', fromRow: 1, fromCol: 1, toRow: 1, toCol: 2 })).success).toBe(true);
    expect(d.xml()).toMatch(/<w:tc><w:tcPr>.*?<\/w:tcPr><w:p[ >].*?<w:t>A<\/w:t>.*?<\/w:p><w:tbl>.*?inner.*?<\/w:tbl><w:p[^>]*\/><\/w:tc>/);
    await valid(d);
  });

  it('the paragraphs that move keep their ids and their formatting', async () => {
    const para = (id: string, text: string) => `<w:p w14:paraId="${id}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
    const d = await open(table([3000, 3000], `<w:tr><w:tc><w:tcPr>${w(3000)}</w:tcPr>${para('0A0A0A01', 'One')}</w:tc><w:tc><w:tcPr>${w(3000)}</w:tcPr>${para('0A0A0A02', 'Two')}</w:tc></w:tr>`));
    expect((await d.run({ operation: 'mergeCells', fromRow: 1, fromCol: 1, toRow: 1, toCol: 2 })).success).toBe(true);
    const xml = d.xml();
    expect(xml).toContain('0A0A0A01');
    expect(xml).toContain('0A0A0A02');
    expect(xml.match(/<w:jc w:val="right"\/>/g)).toHaveLength(2);
    expect(xml.match(/<w:b\/>/g)).toHaveLength(2);
  });

  it('split: paragraphs keep their formatting when they go to another cell', async () => {
    const p = (t: string) => `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t>${t}</w:t></w:r></w:p>`;
    const d = await open(table([4000], `<w:tr><w:tc><w:tcPr>${w(4000)}<w:shd w:val="clear" w:color="auto" w:fill="DDEEFF"/><w:vAlign w:val="center"/></w:tcPr>${p('a')}${p('b')}</w:tc></w:tr>`));
    expect((await d.run({ operation: 'splitCell', rowIndex: 1, colIndex: 1, columns: 2 })).success).toBe(true);
    const xml = d.xml();
    expect(xml.match(/w:fill="DDEEFF"/g)).toHaveLength(2);
    expect(xml.match(/<w:vAlign w:val="center"\/>/g)).toHaveLength(2);
    expect(xml.match(/<w:jc w:val="center"\/>/g)).toHaveLength(2);
    expect(d.shape()!.rows[0].map((c) => c.t)).toEqual(['a', 'b']);
    await valid(d);
  });

  it('split: a new empty cell takes the paragraph and run formatting of the cell it comes from', async () => {
    const d = await open(table([4000], `<w:tr><w:tc><w:tcPr>${w(4000)}</w:tcPr><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="C00000"/></w:rPr><w:t>only</w:t></w:r></w:p></w:tc></w:tr>`));
    expect((await d.run({ operation: 'splitCell', rowIndex: 1, colIndex: 1, columns: 2 })).success).toBe(true);
    const cells = d.xml().match(/<w:tc>[\s\S]*?<\/w:tc>/g)!;
    expect(cells[1]).toContain('<w:jc w:val="right"/>');
    expect(cells[1]).toContain('<w:b/>');
    expect(cells[1]).toContain('C00000');
  });
});

describe('limits and odd shapes', () => {
  it('a row of more than 63 cells is refused, and nothing changes', async () => {
    const cells = Array.from({ length: 62 }, (_, i) => `c${i}`);
    const rows = [cells];
    const d = await open(tableXml(Array(62).fill(150), rows));
    const before = d.xml();
    const out = await d.run({ operation: 'splitCell', rowIndex: 1, colIndex: 1, columns: 3 });
    expect(out.success).toBe(false);
    expect(JSON.stringify(out.errors)).toMatch(/more than 63 cells/);
    expect(d.xml()).toBe(before);
    expect((await d.run({ operation: 'splitCell', rowIndex: 1, colIndex: 1, columns: 2 })).success).toBe(true);
  });

  it('a split that would make a cell narrower than one point is refused', async () => {
    const d = await open(tableXml([30, 3000], [['a', 'b']]));
    const out = await d.run({ operation: 'splitCell', rowIndex: 1, colIndex: 1, columns: 2 });
    expect(out.success).toBe(false);
    expect(JSON.stringify(out.errors)).toMatch(/narrower than 1 pt/);
  });

  it('split: a row that starts after empty grid columns keeps its place when a new edge falls in the empty part', async () => {
    const rows =
      `<w:tr>${tc('A', w(2000))}${tc('B', w(2000))}${tc('C', w(2000))}</w:tr>` +
      `<w:tr><w:trPr><w:gridBefore w:val="2"/><w:wBefore w:w="4000" w:type="dxa"/></w:trPr>${tc('Z', w(2000))}</w:tr>`;
    const d = await open(table([2000, 2000, 2000], rows));
    expect((await d.run({ operation: 'splitCell', rowIndex: 1, colIndex: 1, columns: 2 })).success).toBe(true);
    const shape = d.shape()!;
    expect(shape.grid).toEqual([1000, 1000, 2000, 2000]);
    // The first row is A (two grid columns' worth), B and C; the second still starts where it did: at 4000.
    expect(shape.rows[1].map((c) => [c.t, c.c, c.s])).toEqual([['Z', 3, 1]]);
    expect(d.xml()).toContain('<w:gridBefore w:val="3"/>');
    await valid(d);
  });

  it('a table without a grid gets one when a cell is split', async () => {
    const d = await open(`<w:tbl><w:tblPr/><w:tr>${tc('A', w(3000))}${tc('B', w(3000))}</w:tr></w:tbl><w:p/>`);
    expect((await d.run({ operation: 'splitCell', rowIndex: 1, colIndex: 2, columns: 2 })).success).toBe(true);
    await valid(d);
    expect(d.shape()!.rows[0]).toHaveLength(3);
  });

  it('merging cells that include an empty grid area is refused', async () => {
    const rows = `<w:tr>${tc('A', w(2000))}${tc('B', w(2000))}${tc('C', w(2000))}</w:tr><w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr>${tc('X', w(2000))}${tc('Y', w(2000))}</w:tr>`;
    const d = await open(table([2000, 2000, 2000], rows));
    const out = await d.run({ operation: 'mergeCells', fromRow: 1, fromCol: 1, toRow: 2, toCol: 2 });
    expect(out.success).toBe(false);
    expect(JSON.stringify(out.errors)).toMatch(/does not have/);
  });

  it('split: the cell is found by any grid column it covers', async () => {
    const d = await open(tableXml([1000, 1000, 1000], [[{ t: 'wide', span: 3 }], ['a', 'b', 'c']]));
    expect((await d.run({ operation: 'splitCell', rowIndex: 1, colIndex: 3 })).success).toBe(true);
    expect(d.shape()!.rows[0].map((c) => c.s)).toEqual([1, 1, 1]);
    expect(show(d.shape())).toContain('wide');
  });
});

describe('columns on a merged table', () => {
  const merged = () => tableXml([1500, 2500, 2000, 3000], [['r1c1', 'r1c2', 'r1c3', 'r1c4'], [{ t: 'head', span: 3 }, 'r2c4'], ['r3c1', 'r3c2', 'r3c3', 'r3c4']]);
  async function apply(operations: unknown[]) {
    const parser = new DocxParser(makeDocx({ body: merged() }));
    const ast = await parser.getAST();
    const result = await new OperationEngine(ast, parser).executeBatch({ operations: operations as never });
    return { parser, result };
  }

  it('deleteColumn through a merged cell keeps its text and narrows it', async () => {
    const { parser, result } = await apply([{ action: 'table', operation: 'deleteColumn', target: 'table:1', index: 2 }]);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    const xml = parser.readDocumentXml();
    expect(xml).toContain('head');
    expect(xml.match(/<w:gridCol /g)).toHaveLength(3);
    expect(xml).toMatch(/<w:gridSpan w:val="2"\/>/);
  });

  it('addColumn inside a merged cell widens it and adds a cell to the other rows', async () => {
    const { parser, result } = await apply([{ action: 'table', operation: 'addColumn', target: 'table:1', afterIndex: 1, width: 1000 }]);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    const xml = parser.readDocumentXml();
    expect(xml.match(/<w:gridCol /g)).toHaveLength(5);
    expect(xml).toMatch(/<w:gridSpan w:val="4"\/>/);
    // The table fitted the text width (9000 of 9360 twips); 10000 would not, so the columns are scaled (decision 7), the asked 1000 kept.
    expect(xml).toMatch(/<w:tblW w:w="9360" w:type="dxa"\/>/);
    expect(xml).toMatch(/<w:gridCol w:w="1000"\/>/);
    expect(xml.match(/<w:tc>/g) ?? xml.match(/<w:tc[ >]/g)).toHaveLength(5 + 2 + 5);
  });

  it('setColumnWidths sets every cell from the grid, merged cells by their sum', async () => {
    const { parser, result } = await apply([{ action: 'table', operation: 'setColumnWidths', target: 'table:1', widths: [1000, 1000, 1000, 1000] }]);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    const xml = parser.readDocumentXml();
    expect(xml).toMatch(/<w:tcW w:w="3000" w:type="dxa"\/>/);
    expect(xml).toMatch(/<w:tblW w:w="4000" w:type="dxa"\/>/);
  });

  it('setColumnWidths with the wrong number of widths is refused and names the grid', async () => {
    const { result } = await apply([{ action: 'table', operation: 'setColumnWidths', target: 'table:1', widths: [1000, 1000] }]);
    expect(result.success).toBe(false);
    expect(JSON.stringify(result.errors)).toContain('4 grid columns');
  });

  it('deleteColumn on a one-column table is refused', async () => {
    const parser = new DocxParser(makeDocx({ body: tableXml([4000], [['a'], ['b']]) }));
    const ast = await parser.getAST();
    const result = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'table', operation: 'deleteColumn', target: 'table:1', index: 1 }] as never });
    expect(result.success).toBe(false);
  });
});

describe('rows beside vertical merges', () => {
  const rows = [['r1c1', 'r1c2'], ['r2c1', { t: 'keep', v: 'restart' }], ['r3c1', { t: '', v: 'continue' }], ['r4c1', 'r4c2']];
  async function apply(operations: unknown[]) {
    const parser = new DocxParser(makeDocx({ body: tableXml([3000, 3000], rows as never) }));
    const ast = await parser.getAST();
    const result = await new OperationEngine(ast, parser).executeBatch({ operations: operations as never });
    return { parser, result };
  }

  it('deleting the first row of a merge keeps its text in the next row, which starts the merge', async () => {
    const { parser, result } = await apply([{ action: 'table', operation: 'deleteRow', target: 'table:1', index: 2 }]);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    const xml = parser.readDocumentXml();
    expect(xml).toContain('keep');
    expect(xml).not.toContain('r2c1');
    // The merge was two rows; one is left, so it is a plain cell again.
    expect(xml).not.toContain('w:vMerge');
  });

  it('text for a new cell inside a merge is refused instead of hidden', async () => {
    const { result } = await apply([{ action: 'table', operation: 'addRow', target: 'table:1', afterIndex: 2, cells: ['x', 'hidden'] }]);
    expect(result.success).toBe(false);
    expect(JSON.stringify(result.errors)).toContain('inside a merged cell');
  });
});
