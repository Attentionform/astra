/**
 * A new table's columns follow its content when equal columns would cut a word (a narrow section such as a newsletter column): the header
 * words are kept whole first, then the body words as far as the width allows, and the widths add up to the width of the section.
 */
import { describe, it, expect } from 'vitest';
import { DocxParser, composeDocument } from '../../packages/engine/src/internal';
import { estimateTextWidth, fitColumnWidths, fitTable } from '../../packages/engine/src/operations/table-fit';

const HEADER = ['Department', 'Headcount', 'Quarterly revenue', 'Notes'];
const ROWS = [
  ['Engineering', '120', '$1,240,000', 'Hiring continues'],
  ['Customer Success', '45', '$310,500', 'New onboarding program'],
  ['Infrastructure', '18', '$95,000', 'Migration completed'],
];

describe('fitColumnWidths', () => {
  it('keeps equal columns when they hold every word', () => {
    expect(fitColumnWidths(HEADER, ROWS, 9360, 320)).toBeNull();
    expect(fitColumnWidths(['A', 'B'], [['x', 'y']], 2000, 160)).toBeNull();
  });

  it('adds up to the available width and gives every header word room in a narrow section', () => {
    const widths = fitColumnWidths(HEADER, ROWS, 4440, 160)!;
    expect(widths).not.toBeNull();
    expect(widths.reduce((a, b) => a + b, 0)).toBe(4440);
    ['Department', 'Headcount', 'Quarterly', 'Notes'].forEach((word, c) => {
      expect(widths[c], word).toBeGreaterThanOrEqual(estimateTextWidth(word, true) + 120);
    });
  });

  it('gives a column of long text more than a column of short numbers', () => {
    const widths = fitColumnWidths(['Id', 'Description'], [['1', 'A long description of what this row stands for in the table']], 1900, 160)!;
    expect(widths[1]).toBeGreaterThan(widths[0] * 2);
  });

  it('shares the width in proportion when even the header words do not fit', () => {
    const widths = fitColumnWidths(['Extraordinarily', 'Supercalifragilistic'], [['a', 'b']], 1500, 160)!;
    expect(widths.reduce((a, b) => a + b, 0)).toBe(1500);
    expect(widths[1]).toBeGreaterThan(widths[0]);
  });

  it('reads a link as its text and ignores emphasis marks', () => {
    const plain = fitColumnWidths(['Name'], [['Documentation']], 700, 100);
    const marked = fitColumnWidths(['Name'], [['**[Documentation](https://example.com/a/very/long/path/that/is/not/shown)**']], 700, 100);
    expect(marked).toEqual(plain);
  });
});

describe('fitTable', () => {
  const word = (text: string, size: number): number => estimateTextWidth(text, false, size) + 120 + 20;

  it('keeps the size when the longest words fit side by side', () => {
    expect(fitTable(HEADER, ROWS, 9360, 120, 22)).toEqual({ widths: null, broken: false });
  });

  it('makes the text only as small as it takes, so that every word fits its column', () => {
    const fit = fitTable(HEADER, ROWS, 4440, 120, 22);
    expect(fit.broken).toBe(false);
    expect(fit.size).toBeGreaterThanOrEqual(16);
    expect(fit.size).toBeLessThan(22);
    ['Infrastructure', 'Headcount', '$1,240,000', 'Migration'].forEach((text, c) => expect(fit.widths![c], text).toBeGreaterThanOrEqual(word(text, fit.size!)));
  });

  it('stops at 8 pt and says that a word breaks', () => {
    const fit = fitTable(['a', 'b'], [['Pneumonoultramicroscopicsilicovolcanoconiosis', 'x']], 1500, 120, 22);
    expect(fit).toMatchObject({ size: 16, broken: true });
  });

  it('breaks Chinese text between its characters, so long sentences do not make it small', () => {
    expect(fitTable(['项目', '说明'], [['甲', '这是一段很长的中文说明文字没有任何空格但是可以在任意字符之间换行']], 4440, 120, 22).size).toBeUndefined();
  });
});

describe('a table composed into a narrow section', () => {
  const MD = '# News\n\n## Results\n\n| Department | Headcount | Quarterly revenue | Notes |\n| --- | --- | --- | --- |\n'
    + ROWS.map((r) => `| ${r.join(' | ')} |`).join('\n') + '\n';

  it('newsletter: the columns follow the content and fill the column of the page', async () => {
    const parser = DocxParser.createNewDocument('newsletter');
    expect((await composeDocument(parser, MD)).success).toBe(true);
    const xml = parser.readDocumentXml();
    const grid = [...[...xml.matchAll(/<w:tblGrid>([^]*?)<\/w:tblGrid>/g)].pop()![1].matchAll(/w:w="(\d+)"/g)].map((m) => Number(m[1]));
    expect(grid).toHaveLength(4);
    expect(new Set(grid).size).toBeGreaterThan(1);
    // The words are whole at the size that the table has: each column holds its longest header word plus the cell margins.
    const size = Number(/<w:sz w:val="(\d+)"/.exec(xml.slice(xml.lastIndexOf('<w:tbl>')))?.[1] ?? 22);
    ['Department', 'Headcount', 'Quarterly', 'Notes'].forEach((word, c) => expect(grid[c], word).toBeGreaterThanOrEqual(estimateTextWidth(word, true, size) + 120));
    // Narrow section: smaller side margins in the cells, so the words fit.
    expect(xml).toMatch(/<w:tblCellMar>[^]*?<w:left w:w="60"/);
  });

  it('newsletter: a table that can fit keeps every body word whole too', async () => {
    const md = '# News\n\n## Teams\n\n| Department | Headcount | Notes |\n| --- | --- | --- |\n| Infrastructure | 18 | Migration completed |\n| Customer Success | 45 | New onboarding program |\n';
    const parser = DocxParser.createNewDocument('newsletter');
    expect((await composeDocument(parser, md)).success).toBe(true);
    const grid = [...[...parser.readDocumentXml().matchAll(/<w:tblGrid>([^]*?)<\/w:tblGrid>/g)].pop()![1].matchAll(/w:w="(\d+)"/g)].map((m) => Number(m[1]));
    ['Infrastructure', 'Headcount', 'onboarding'].forEach((word, c) => expect(grid[c], word).toBeGreaterThanOrEqual(estimateTextWidth(word, c === 1) + 120));
  });

  it('a page-wide section keeps equal columns and the usual margins', async () => {
    const parser = DocxParser.createNewDocument('blank');
    expect((await composeDocument(parser, MD)).success).toBe(true);
    const xml = parser.readDocumentXml();
    const grid = [...[...xml.matchAll(/<w:tblGrid>([^]*?)<\/w:tblGrid>/g)].pop()![1].matchAll(/w:w="(\d+)"/g)].map((m) => Number(m[1]));
    expect(new Set(grid).size).toBe(1);
    expect(xml).toMatch(/<w:tblCellMar>[^]*?<w:left w:w="160"/);
  });
});

describe('the text of a table that is made smaller', () => {
  const MD = '| Department | Headcount | Quarterly revenue | Notes |\n| --- | --- | --- | --- |\n'
    + ROWS.map((r) => `| ${r.join(' | ')} |`).join('\n') + '\n';
  // The last table: a template may have a table of its own (the newsletter's masthead) before the composed one.
  const sizes = (xml: string): string[] => [...xml.slice(xml.lastIndexOf('<w:tbl>')).match(/<w:tbl>[^]*<\/w:tbl>/)![0].matchAll(/<w:sz w:val="(\d+)"/g)].map((m) => m[1]);

  it('newsletter: every run of the table has the smaller size, and the result says so', async () => {
    const parser = DocxParser.createNewDocument('newsletter');
    const result = await composeDocument(parser, MD);
    expect(result.success).toBe(true);
    const found = sizes(parser.readDocumentXml());
    expect(new Set(found).size).toBe(1);
    expect(Number(found[0])).toBeLessThan(22);
    expect(result.warnings.join(' ')).toMatch(/table text set to .* pt/);
  });

  it('a page of one column keeps the size of the text', async () => {
    const parser = DocxParser.createNewDocument('report');
    const result = await composeDocument(parser, MD);
    expect(result.warnings.join(' ')).not.toMatch(/table text/);
    expect(sizes(parser.readDocumentXml())).toEqual([]);
  });
});
