/**
 * A table that ASTra makes carries the widths Word writes for its own tables: a width in twips on the table (the sum
 * of its grid) and a width on every cell. Without them Word lays the table out with a grid of its own on screen, and
 * rows marked as inserted or deleted came out of line with the others (owner gate G1-1, checked in a visible Word).
 */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, createBlankDocxBuffer, validateDocxBuffer } from '@attentionform/astra-engine';
import { composeDocument } from '../../packages/engine/src/compose/markdown';
import { makeDocx } from '../helpers/make-docx';

async function session(buffer: Buffer = createBlankDocxBuffer('blank')) {
  const parser = new DocxParser(buffer);
  const ast: any = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const xml = () => new AdmZip(parser.rezip(ast)).readAsText('word/document.xml');
  const run = (operations: unknown[]) => engine.executeBatch({ operations } as any);
  const anchor = ast.sections[0].nodes[0].id as string;
  return { run, xml, anchor, parser, ast };
}

const insertTable = (anchor: string, cols: number) => ({
  action: 'insert', type: 'table', id: 'tbl_w', anchor, position: 'after',
  headers: Array.from({ length: cols }, (_, i) => `H${i + 1}`),
  rows: [Array.from({ length: cols }, (_, c) => `a${c + 1}`), Array.from({ length: cols }, (_, c) => `b${c + 1}`)],
});
const tables = (xml: string) => [...xml.matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/g)].map((m) => m[0]);
const grid = (tbl: string) => [...tbl.matchAll(/<w:gridCol w:w="(\d+)"\/>/g)].map((m) => Number(m[1]));
const tblW = (tbl: string) => tbl.match(/<w:tblW [^>]*\/>/)![0];
const cellWidths = (tbl: string) =>
  [...tbl.matchAll(/<w:tr[ >][\s\S]*?<\/w:tr>/g)].map((tr) =>
    [...tr[0].matchAll(/<w:tc>([\s\S]*?)<\/w:tc>/g)].map((tc) => tc[1].match(/<w:tcW w:w="(\d+)" w:type="(\w+)"\/>/)?.slice(1).join(':') ?? 'none'));
const sum = (a: number[]) => a.reduce((x, y) => x + y, 0);

function expectWordWidths(tbl: string, total: number, cols: number) {
  const g = grid(tbl);
  expect(g).toHaveLength(cols);
  expect(sum(g)).toBeGreaterThan(total - cols);
  expect(sum(g)).toBeLessThanOrEqual(total + cols);
  expect(tblW(tbl)).toBe(`<w:tblW w:w="${sum(g)}" w:type="dxa"/>`);
  for (const row of cellWidths(tbl)) expect(row).toEqual(g.map((w) => `${w}:dxa`));
}

describe('tables ASTra makes carry the widths Word writes', () => {
  it('insert table: the table width is the sum of the grid in twips, and every cell has its width', async () => {
    const s = await session();
    const res: any = await s.run([insertTable(s.anchor, 3)]);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    const [t] = tables(s.xml());
    expectWordWidths(t, 9360, 3);
    expect((await validateDocxBuffer(s.parser.rezip(s.ast))).ok).toBe(true);
  });

  it('in a section with two text columns the table is one column wide', async () => {
    const s = await session();
    expect((await s.run([{ action: 'section', operation: 'setColumns', columns: 2, spacing: 720 }])).success).toBe(true);
    const res: any = await s.run([insertTable(s.anchor, 2)]);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    const [t] = tables(s.xml());
    expectWordWidths(t, (9360 - 720) / 2, 2);
  });

  it('a Markdown table made by compose carries the widths', async () => {
    const parser = new DocxParser(createBlankDocxBuffer('blank'));
    await parser.getAST();
    const result: any = await composeDocument(parser, '# Plan\n\n| Task | Owner | Due |\n|---|---|---|\n| Design | Ana | Mon |\n| Build | Raj | Wed |\n');
    expect(result.success ?? true, JSON.stringify(result.errors)).toBe(true);
    const [t] = tables(new AdmZip(parser.rezip()).readAsText('word/document.xml'));
    expectWordWidths(t, 9360, 3);
  });

  it('with Track Changes on, a row added later and a deleted row keep the widths of the grid', async () => {
    const made = await session();
    expect((await made.run([insertTable(made.anchor, 3)])).success).toBe(true);
    // The table ASTra made, in a document with Track Changes on.
    const s = await session(makeDocx({ body: `<w:p><w:r><w:t>Intro</w:t></w:r></w:p>${tables(made.xml())[0]}`, settings: '<w:trackRevisions/>' }));
    const table = s.ast.sections[0].nodes.find((n: any) => n.type === 'table').id;
    const res: any = await s.run([
      { action: 'table', target: table, operation: 'deleteRow', rowIndex: 1 },
      { action: 'table', target: table, operation: 'addRow', afterIndex: 1, cells: ['c1', 'c2', 'c3'] },
    ]);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    const [t] = tables(s.xml());
    expect(t).toMatch(/<w:trPr>(?:(?!<\/w:trPr>)[^])*<w:del /);
    expect(t).toMatch(/<w:trPr>(?:(?!<\/w:trPr>)[^])*<w:ins /);
    expectWordWidths(t, 9360, 3);
    const v = await validateDocxBuffer(s.parser.rezip(s.ast));
    expect(v.ok, JSON.stringify(v.errors)).toBe(true);
  });
});
