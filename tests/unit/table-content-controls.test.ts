/**
 * Rows and cells inside content controls are part of the table. Readers that looked only at direct `w:tr` and
 * `w:tc` children read a table with a content control in its first cell as one column wide, so `updateCell` at
 * column 1 overwrote the second cell, and a row in a content control was not counted, so an edit of row 2 wrote
 * into row 3. Success was reported each time.
 */
import { describe, expect, it } from 'vitest';
import { DocxParser, OperationEngine, validateDocxBuffer } from '@attentionform/astra-engine';
import { extractTableGrid, renderTableGrid } from '../../packages/engine/src/toon';
import { readTableGrid, tableRows } from '../../packages/engine/src/ooxml/table-grid';
import { makeDocx } from '../helpers/make-docx';

const cell = (text: string, tcPr = '') => `<w:tc>${tcPr}<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const control = (inner: string, id: number) => `<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
const row = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`;
const table = (grid: number, ...rows: string[]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="${grid * 2000}" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(grid)}</w:tblGrid>${rows.join('')}</w:tbl><w:p/>`;

async function open(body: string) {
  const parser = new DocxParser(makeDocx({ body }));
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const node = ast.sections[0].nodes.find((n) => n.type === 'table')!;
  const run = async (op: Record<string, unknown>) => {
    const out = await engine.executeBatch({ operations: [{ action: 'table', target: node.id, ...op }] as never });
    return out;
  };
  const cells = (): string[][] =>
    tableRows(node.xml as Element).map((tr) =>
      readTableGrid(node.xml as Element).rows.find((r) => r.tr === tr)!.cells.map((c) => c.tc.textContent ?? ''),
    );
  return { parser, ast, engine, node, run, cells, id: node.id };
}

describe('cells inside content controls', () => {
  const body = table(2, row(control(cell('A1'), 1), cell('B1')), row(cell('A2'), cell('B2')));

  it('are read as columns of the table', async () => {
    const t = await open(body);
    expect(readTableGrid(t.node.xml as Element).columns).toBe(2);
    expect(renderTableGrid(extractTableGrid(t.node.xml as Element))).toBe('r1c1 A1 | r1c2 B1 ; r2c1 A2 | r2c2 B2');
  });

  it('updateCell at column 1 writes the cell in the content control and leaves column 2 alone', async () => {
    const t = await open(body);
    expect((await t.run({ operation: 'updateCell', rowIndex: 1, colIndex: 1, text: 'New' })).success).toBe(true);
    expect(t.cells()).toEqual([['New', 'B1'], ['A2', 'B2']]);
  });

  it('updateCell at column 2 writes the second cell', async () => {
    const t = await open(body);
    expect((await t.run({ operation: 'updateCell', rowIndex: 1, colIndex: 2, text: 'New' })).success).toBe(true);
    expect(t.cells()).toEqual([['A1', 'New'], ['A2', 'B2']]);
  });

  it('a cell address names the cell in the content control', async () => {
    const t = await open(body);
    const out = await t.engine.executeBatch({
      operations: [{ action: 'replace', target: `${t.id}:r1c1`, text: 'Addressed' }] as never,
    });
    expect(out.success, JSON.stringify(out.errors)).toBe(true);
    expect(t.cells()).toEqual([['Addressed', 'B1'], ['A2', 'B2']]);
  });

  it('every cell in a content control is a column, and the table stays valid', async () => {
    const t = await open(table(3, row(control(cell('A1') + cell('B1'), 1), cell('C1')), row(cell('A2'), cell('B2'), cell('C2'))));
    expect(readTableGrid(t.node.xml as Element).columns).toBe(3);
    expect((await t.run({ operation: 'updateCell', rowIndex: 1, colIndex: 3, text: 'End' })).success).toBe(true);
    expect(t.cells()[0]).toEqual(['A1', 'B1', 'End']);
    expect((await validateDocxBuffer(t.parser.rezip())).errors).toEqual([]);
  });
});

describe('rows inside content controls', () => {
  const body = table(2, row(cell('A1'), cell('B1')), control(row(cell('A2'), cell('B2')), 2), row(cell('A3'), cell('B3')));

  it('are counted', async () => {
    const t = await open(body);
    expect(tableRows(t.node.xml as Element)).toHaveLength(3);
    expect(renderTableGrid(extractTableGrid(t.node.xml as Element))).toBe('r1c1 A1 | r1c2 B1 ; r2c1 A2 | r2c2 B2 ; r3c1 A3 | r3c2 B3');
  });

  it('an edit of row 2 writes row 2, not row 3', async () => {
    const t = await open(body);
    expect((await t.run({ operation: 'updateCell', rowIndex: 2, colIndex: 1, text: 'Two' })).success).toBe(true);
    expect(t.cells()).toEqual([['A1', 'B1'], ['Two', 'B2'], ['A3', 'B3']]);
  });

  it('deleteRow 2 removes row 2', async () => {
    const t = await open(body);
    expect((await t.run({ operation: 'deleteRow', index: 2 })).success).toBe(true);
    expect(t.cells()).toEqual([['A1', 'B1'], ['A3', 'B3']]);
  });

  it('addRow after row 2 adds a row between rows 2 and 3, with the formatting of row 2', async () => {
    const t = await open(body);
    expect((await t.run({ operation: 'addRow', afterIndex: 2, cells: ['x', 'y'] })).success).toBe(true);
    expect(t.cells()).toEqual([['A1', 'B1'], ['A2', 'B2'], ['x', 'y'], ['A3', 'B3']]);
    expect((await validateDocxBuffer(t.parser.rezip())).errors).toEqual([]);
  });

  it('the table is not refused as having no rows when every row is in a content control', async () => {
    const t = await open(table(2, control(row(cell('A1'), cell('B1')) + row(cell('A2'), cell('B2')), 3)));
    expect((await t.run({ operation: 'updateCell', rowIndex: 2, colIndex: 2, text: 'Z' })).success).toBe(true);
    expect(t.cells()).toEqual([['A1', 'B1'], ['A2', 'Z']]);
    expect((await validateDocxBuffer(t.parser.rezip())).errors).toEqual([]);
  });
});
