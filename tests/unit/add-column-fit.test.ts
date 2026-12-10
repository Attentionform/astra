/**
 * addColumn and the space of the table (decision 7 of the plan): a table that fitted keeps fitting; the columns are scaled.
 */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, createBlankDocxBuffer, validateDocxBuffer } from '@attentionform/astra-engine';

async function session() {
  const parser = new DocxParser(createBlankDocxBuffer('blank'));
  const ast: any = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const zip = () => new AdmZip(parser.rezip(ast));
  const xml = () => zip().readAsText('word/document.xml');
  const run = (operations: unknown[]) => engine.executeBatch({ operations } as any);
  const anchor = ast.sections[0].nodes[0].id as string;
  return { run, xml, zip, anchor, parser, ast };
}

const insertTable = (anchor: string, cols = 4, rows = 3, extra: Record<string, unknown> = {}) => ({
  action: 'insert', type: 'table', id: 'tbl_a', anchor, position: 'after',
  headers: Array.from({ length: cols }, (_, i) => `H${i + 1}`),
  rows: Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => `r${r + 1}c${c + 1}`)),
  ...extra,
});
const op = (operation: string, extra: Record<string, unknown> = {}) => ({ action: 'table', target: 'tbl_a', operation, ...extra });
const tblOf = (xml: string) => xml.match(/<w:tbl>[\s\S]*?<\/w:tbl>/)![0];
const grid = (tbl: string) => [...tbl.matchAll(/<w:gridCol w:w="(\d+)"\/>/g)].map((m) => Number(m[1]));
const tblW = (tbl: string) => tbl.match(/<w:tblW [^>]*\/>/)![0];
const rowCellWidths = (tbl: string) => [...tbl.matchAll(/<w:tr[ >][\s\S]*?<\/w:tr>/g)].map((tr) => [...tr[0].matchAll(/<w:tcW w:w="(\d+)" w:type="(\w+)"\/>/g)].map((m) => `${m[1]}:${m[2]}`));
const sum = (a: number[]) => a.reduce((x, y) => x + y, 0);
async function fails(s: { run: (o: unknown[]) => Promise<any> }, ops: unknown[], re: RegExp) {
  const res = await s.run(ops);
  expect(res.success).toBe(false);
  expect(JSON.stringify(res)).toMatch(re);
}


/** Decision 7 (plan section 9): a new column that would push a table past its space scales the columns so the table still fits. */
const rowSums = (t: string) => rowCellWidths(t).map((cells) => sum(cells.map((c) => Number(c.split(':')[0]))));
const valid = async (s: Awaited<ReturnType<typeof session>>) => expect((await validateDocxBuffer(s.parser.rezip(s.ast))).ok).toBe(true);

describe('addColumn keeps a table that fitted inside its space (decision 7)', () => {
  it('a full-width table in twips: every column is scaled, the table stays 6.5 in, and the caller is told', async () => {
    const s = await session();
    await s.run([insertTable(s.anchor), op('setTableWidth', { widthIn: 6.5 })]);
    const res: any = await s.run([op('addColumn', { afterIndex: 4 })]);
    expect(res.success).toBe(true);
    const t = tblOf(s.xml());
    expect(sum(grid(t))).toBe(9360);
    expect(grid(t)).toEqual([1872, 1872, 1872, 1872, 1872]);
    expect(tblW(t)).toBe('<w:tblW w:w="9360" w:type="dxa"/>');
    for (const total of rowSums(t)) expect(total).toBe(9360);
    expect(res.warnings.join('\n')).toMatch(/addColumn scaled the columns .* so the table still fits/);
    await valid(s);
  });

  it('a percentage table keeps its percentage, and its grid keeps its total', async () => {
    const s = await session();
    await s.run([insertTable(s.anchor), op('setTableWidth', { widthPercent: 100 })]);
    const before = sum(grid(tblOf(s.xml())));
    const res: any = await s.run([op('addColumn', { afterIndex: 2 })]);
    expect(res.success).toBe(true);
    const t = tblOf(s.xml());
    expect(tblW(t)).toBe('<w:tblW w:w="5000" w:type="pct"/>');
    expect(sum(grid(t))).toBe(before);
    expect(new Set(grid(t)).size).toBe(1);
    await valid(s);
  });

  it('a table that was already wider than its space is not shrunk', async () => {
    const s = await session();
    await s.run([insertTable(s.anchor), op('setTableWidth', { widthIn: 8 })]);
    const res: any = await s.run([op('addColumn', { afterIndex: 4 })]);
    expect(res.success).toBe(true);
    expect(sum(grid(tblOf(s.xml())))).toBe(11520 + 2880);
    expect(res.warnings.join('\n')).not.toMatch(/scaled the columns/);
  });

  it('a table with room for the new column grows and nothing is scaled', async () => {
    const s = await session();
    await s.run([insertTable(s.anchor), op('setTableWidth', { widthIn: 4 })]);
    const res: any = await s.run([op('addColumn', { afterIndex: 4, width: 1440 })]);
    expect(sum(grid(tblOf(s.xml())))).toBe(5760 + 1440);
    expect(res.warnings.join('\n')).not.toMatch(/scaled the columns/);
  });

  it('a width the caller asked for is kept, and the other columns make room', async () => {
    const s = await session();
    await s.run([insertTable(s.anchor), op('setTableWidth', { widthIn: 6.5 })]);
    await s.run([op('addColumn', { afterIndex: 4, width: 3000 })]);
    const g = grid(tblOf(s.xml()));
    expect(g[4]).toBe(3000);
    expect(sum(g)).toBe(9360);
    expect(g.slice(0, 4)).toEqual([1590, 1590, 1590, 1590]);
  });

  it('a width that leaves no room for the other columns is refused and nothing changes', async () => {
    const s = await session();
    await s.run([insertTable(s.anchor), op('setTableWidth', { widthIn: 6.5 })]);
    const before = tblOf(s.xml());
    await fails(s, [op('addColumn', { afterIndex: 4, width: 9350 })], /no room for the other columns/);
    expect(tblOf(s.xml())).toBe(before);
  });

  it('a merged header keeps covering the same columns, and every row still adds up', async () => {
    const s = await session();
    await s.run([insertTable(s.anchor, 3, 2), op('setTableWidth', { widthIn: 6.5 }), op('mergeCells', { fromRow: 1, fromCol: 1, toRow: 1, toCol: 2 })]);
    await s.run([op('addColumn', { afterIndex: 1 })]);
    const t = tblOf(s.xml());
    expect(sum(grid(t))).toBe(9360);
    for (const total of rowSums(t)) expect(total).toBe(9360);
    expect(t).toMatch(/<w:gridSpan w:val="3"\/>/);
    await valid(s);
  });
});
