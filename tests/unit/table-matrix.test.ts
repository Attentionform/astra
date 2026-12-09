/**
 * Every table operation on every kind of table: after each one, every row still covers exactly the grid, a vertical
 * merge still starts somewhere, no text outside the deleted row or column is lost, and the file is valid.
 * A refused operation leaves the table as it was.
 */
import { describe, expect, it } from 'vitest';
import { DocxParser, OperationEngine, validateDocxBuffer } from '@attentionform/astra-engine';
import { readTableGrid } from '../../packages/engine/src/ooxml/table-grid';
import { makeDocx } from '../helpers/make-docx';

import { operations, shapes, tableXml, type Row } from '../helpers/table-shapes';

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
