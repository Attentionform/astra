/**
 * Markdown column alignment (`:---`, `:---:`, `---:`) is kept. A column with no mark is right-aligned only when every filled cell is a
 * formatted amount (currency, a percentage, a number with thousands separators or decimals); bare whole numbers such as years, ids and
 * ZIP codes stay as written.
 */
import { describe, it, expect } from 'vitest';
import { DocxParser, composeDocument } from '../../packages/engine/src/internal';

/** The horizontal alignment of every cell of the first table, by row: 'left' when the cell sets none. */
async function alignments(markdown: string, template = 'blank'): Promise<string[][]> {
  const parser = DocxParser.createNewDocument(template as never);
  const result = await composeDocument(parser, markdown);
  expect(result.success, JSON.stringify(result.errors)).toBe(true);
  const table = parser.readDocumentXml().match(/<w:tbl>[^]*?<\/w:tbl>/)![0];
  return (table.match(/<w:tr\b[^]*?<\/w:tr>/g) ?? []).map((row) =>
    (row.match(/<w:tc>[^]*?<\/w:tc>/g) ?? []).map((cell) => cell.match(/<w:jc w:val="(\w+)"/)?.[1] ?? 'left'));
}

describe('Markdown column alignment', () => {
  it('keeps :---, :---: and ---:', async () => {
    const md = '| A | B | C |\n| :--- | :---: | ---: |\n| x | y | z |\n| p | q | r |\n';
    expect(await alignments(md)).toEqual([['left', 'center', 'right'], ['left', 'center', 'right'], ['left', 'center', 'right']]);
  });

  it('a mark wins over the amount rule, and --- ---: aligns bare numbers', async () => {
    const md = '| Year | Id | Cost |\n| ---: | --- | :--- |\n| 2024 | 1001 | $1,200 |\n| 2025 | 1002 | $3,400 |\n';
    expect(await alignments(md)).toEqual([['right', 'left', 'left'], ['right', 'left', 'left'], ['right', 'left', 'left']]);
  });
});

describe('a column with no mark', () => {
  it('right-aligns formatted amounts: currency, percentages, separators, decimals', async () => {
    const md = '| Item | Cost | Change | Units | Ratio |\n| --- | --- | --- | --- | --- |\n| Rent | $12,400 | +21.4% | 1,200 | 3.14 |\n| Fees | $950 | -3% | 15,000 | 0.5 |\n';
    expect(await alignments(md)).toEqual([
      ['left', 'right', 'right', 'right', 'right'],
      ['left', 'right', 'right', 'right', 'right'],
      ['left', 'right', 'right', 'right', 'right'],
    ]);
  });

  it('leaves bare whole numbers as written: years, ids, ZIP codes', async () => {
    const md = '| Year | Order | ZIP |\n| --- | --- | --- |\n| 2024 | 100234 | 90210 |\n| 2025 | 100235 | 10001 |\n';
    expect(await alignments(md)).toEqual([['left', 'left', 'left'], ['left', 'left', 'left'], ['left', 'left', 'left']]);
  });

  it('leaves a column left when one filled cell is not an amount', async () => {
    const md = '| Item | Cost |\n| --- | --- |\n| Rent | $12,400 |\n| Fees | to be agreed |\n';
    expect(await alignments(md)).toEqual([['left', 'left'], ['left', 'left'], ['left', 'left']]);
  });

  it('counts an empty cell and a dash as neutral, and reads amounts inside bold', async () => {
    const md = '| Item | Cost |\n| --- | --- |\n| Rent | **$12,400** |\n| Fees | — |\n| Misc |  |\n';
    expect(await alignments(md)).toEqual([['left', 'right'], ['left', 'right'], ['left', 'right'], ['left', 'right']]);
  });

  it('reads negative and bracketed amounts and other currencies', async () => {
    const md = '| A | B | C |\n| --- | --- | --- |\n| -$5.00 | (€1,200) | £3,400.50 |\n| $0.99 | 1.234,50 € | 12 000 kr |\n';
    const rows = await alignments(md);
    expect(rows[1]).toEqual(['right', 'right', 'right']);
    expect(rows[2]).toEqual(['right', 'right', 'right']);
  });

  it('leaves a column of only dashes or empty cells left', async () => {
    const md = '| A | B |\n| --- | --- |\n| x | — |\n| y |  |\n';
    expect(await alignments(md)).toEqual([['left', 'left'], ['left', 'left'], ['left', 'left']]);
  });
});

describe('what counts as a formatted amount', () => {
  it.each(['$12,400', '+21.4%', '-3%', '1,200', '3.14', '12 000 kr', '€ 5', '$1.2M', '(1,200)', '5 %', 'USD 1,200'])('%s is an amount', async (cell) => {
    const { isFormattedAmount } = await import('../../packages/engine/src/compose/table-alignment');
    expect(isFormattedAmount(cell)).toBe(true);
  });

  it.each(['2024', '100234', '90210', '12:30', '2024-01-05', '10.05.2024', '1.2.3', 'v2.0', 'Q3', 'n/a', '$', '%', '12 apples', '(2024)', '1,2,3'])('%s is not an amount', async (cell) => {
    const { isFormattedAmount } = await import('../../packages/engine/src/compose/table-alignment');
    expect(isFormattedAmount(cell)).toBe(false);
  });
});
