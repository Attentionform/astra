/**
 * Merging and splitting cells and adding and deleting columns, checked against what Word does for the same layouts and operations.
 *
 * tests/fixtures/word-table-oracle.json holds the table Word produced for each case in
 * tests/helpers/table-oracle-cases.mjs (Cell.Merge and Cell.Split through Word's automation). ASTra must produce the
 * same cells: the same text in the same order, the same grid positions and spans, the same vertical merges and the
 * same widths. Where Word refuses, ASTra refuses too, except for the two documented differences below.
 */
import { describe, expect, it } from 'vitest';
import { DocxParser, OperationEngine, validateDocxBuffer } from '@attentionform/astra-engine';
import { makeDocx } from '../helpers/make-docx';
import { canonical, sameShape, show, tableXml, type TableShape } from '../helpers/table-oracle-shapes.mjs';
import { columnCases, mergeCases, rowCases, splitCases, type OracleCase } from '../helpers/table-oracle-cases.mjs';
import fixture from '../fixtures/word-table-oracle.json';

type Recorded = { shape?: TableShape; refused?: string };
const word = fixture as unknown as Record<string, Recorded>;

async function run(c: OracleCase) {
  const parser = new DocxParser(makeDocx({ body: tableXml(c.doc.widths, c.doc.rows) }));
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const result = await engine.executeBatch({ operations: c.astra as never });
  return { parser, result, shape: () => canonical(parser.readDocumentXml()) };
}

/** Cases where ASTra and Word differ on purpose. */
const DIFFERENT = new Set([
  // Word's automation raises an error when the range cuts through a vertical merge; ASTra grows the range to cover it,
  // as it does for a horizontal merge.
  'm08-cut-vmerge',
  'm11-vcut-bottom',
  // Word does nothing when asked to split into 1 column and 1 row; ASTra says so.
  's28-one-by-one',
  // Word deletes a merged cell that spans the deleted column, text and all, and leaves an empty grid column behind.
  // ASTra narrows the merged cell by one column and keeps its text, so the other rows stay aligned.
  'c10-delete-through-span',
  'c11-delete-span-edge',
  'c14-delete-only-span-column',
  // Word deletes the text of a merged cell together with the first row of the merge. ASTra hands the text to the
  // next row of the merge (see table-merge-split-extras.test.ts).
  'r06-delete-merge-start',
  'r10-delete-start-of-pair',
  // Decision 7: a new column that would push a table that fitted past the margin scales every column so the table still
  // fits. Word's automation keeps the widths and lets the table grow. The cells, spans and text are the same as Word's.
  'c01-add-after-2',
  'c02-add-at-end',
  'c03-add-after-1',
]);

describe.each([
  ['mergeCells', mergeCases],
  ['splitCell', splitCases],
  ['addColumn and deleteColumn', columnCases],
  ['addRow and deleteRow beside vertical merges', rowCases],
])('%s agrees with Word', (_name, cases) => {
  for (const c of cases.filter((x) => x.word && !DIFFERENT.has(x.name))) {
    const expected = word[c.name];
    if (expected.refused !== undefined) {
      it(`${c.name}: refused, as Word refuses`, async () => {
        const out = await run(c);
        expect(out.result.success).toBe(false);
        expect(canonical(out.parser.readDocumentXml())).toEqual(canonical(tableXml(c.doc.widths, c.doc.rows)));
      });
    } else {
      it(`${c.name}: same cells as Word`, async () => {
        const out = await run(c);
        expect(out.result.success, JSON.stringify(out.result.errors)).toBe(true);
        const got = out.shape();
        expect(sameShape(got, expected.shape!), `ASTra\n${show(got)}\nWord\n${show(expected.shape!)}`).toBe(true);
        expect((await validateDocxBuffer(out.parser.rezip())).errors).toEqual([]);
      });
    }
  }
});

describe('where ASTra differs from Word on purpose', () => {
  it.each(['c01-add-after-2', 'c02-add-at-end', 'c03-add-after-1'])('%s: the cells of Word, with every width scaled so the table fits the text width', async (name) => {
    const c = columnCases.find((x) => x.name === name)!;
    const out = await run(c);
    expect(out.result.success, JSON.stringify(out.result.errors)).toBe(true);
    const got = out.shape()!;
    const expected = word[name].shape!;
    // The table (9000 twips) fitted the text width (9360); after the new column it is as wide as the text width, no wider.
    const textWidth = 9360;
    expect(c.doc.widths.reduce((a: number, b: number) => a + b, 0)).toBeLessThanOrEqual(textWidth);
    expect(got.grid.reduce((a: number, b: number) => a + b, 0)).toBe(textWidth);
    const factor = textWidth / expected.grid.reduce((a: number, b: number) => a + b, 0);
    const scaled = {
      grid: expected.grid.map((w: number) => w * factor),
      rows: expected.rows.map((r: Array<{ w: number | null }>) => r.map((x) => ({ ...x, w: x.w === null ? null : x.w * factor }))),
    };
    expect(sameShape(got, scaled as never, 3), `ASTra\n${show(got)}\nWord scaled\n${show(scaled as never)}`).toBe(true);
    expect(JSON.stringify(out.result.warnings)).toMatch(/addColumn scaled the columns/);
  });

  it('a range that cuts through a vertical merge grows to cover it, and the result says so', async () => {
    const c = mergeCases.find((x) => x.name === 'm08-cut-vmerge')!;
    const out = await run(c);
    expect(out.result.success).toBe(true);
    const got = out.shape()!;
    // Merged: rows 1 to 3 (the merge covered rows 2 and 3), columns 1 and 2.
    expect(got.rows[0][0]).toMatchObject({ s: 2, v: 'restart', t: 'r1c1¶r1c2¶r2c1¶r2c2¶r3c1' });
    expect(got.rows).toHaveLength(4);
    expect(JSON.stringify(out.result)).toMatch(/grew the range/);
  });

  it('splitting into one column and one row is refused, not reported as done', async () => {
    const c = splitCases.find((x) => x.name === 's28-one-by-one')!;
    const out = await run(c);
    expect(out.result.success).toBe(false);
    expect(JSON.stringify(out.result.errors)).toMatch(/nothing to do/);
  });

  it('a one-cell merge is refused', async () => {
    const c = mergeCases.find((x) => x.name === 'm10-single')!;
    const out = await run(c);
    expect(out.result.success).toBe(false);
    expect(JSON.stringify(out.result.errors)).toMatch(/one cell/);
  });
});
