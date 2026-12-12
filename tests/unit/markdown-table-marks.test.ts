/** Markdown export keeps the marks of table cells, as it does those of paragraphs (W17). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, composeDocument, convertAstToMarkdown } from '../../packages/engine/src/internal';

async function exported(markdown: string): Promise<string> {
  const parser = DocxParser.createNewDocument('blank');
  const result = await composeDocument(parser, markdown);
  expect(result.success).toBe(true);
  const again = new DocxParser(parser.rezip());
  return convertAstToMarkdown(await again.getAST(), again);
}
const rows = (md: string): string[] => md.split('\n').filter((line) => line.startsWith('|'));

describe('table cells in Markdown export', () => {
  const MD = [
    '| Name | *Kind* of |',
    '|---|---|',
    '| **bold** and *it* | `code` with [a link](https://example.com/) |',
    '| H<sub>2</sub>O<br>second line | 5 \\| 6 and ~~gone~~ |',
    '',
  ].join('\n');

  it('keeps bold, italic, code, links, tags, line breaks, strikethrough and pipes', async () => {
    expect(rows(await exported(MD))).toEqual([
      '| Name | *Kind* of |',
      '| --- | --- |',
      '| **bold** and *it* | `code` with [a link](https://example.com/) |',
      '| H<sub>2</sub>O<br>second line | 5 \\| 6 and ~~gone~~ |',
    ]);
  });

  it('comes back the same after a second round', async () => {
    const once = await exported(MD);
    expect(rows(await exported(once))).toEqual(rows(once));
  });

  it('keeps a footnote of a cell with its text', async () => {
    const parser = DocxParser.createNewDocument('blank');
    expect((await composeDocument(parser, 'fact[^1]\n\n| a |\n|---|\n| cell |\n\n[^1]: The source.\n')).success).toBe(true);
    // Compose takes no note marks in a table, but other editors write them: the reference is moved into the cell.
    const zip = new AdmZip(parser.rezip());
    const xml = zip.readAsText('word/document.xml');
    const run = /<w:r>(?:(?!<\/w:r>).)*<w:footnoteReference[^>]*\/><\/w:r>/s.exec(xml)![0];
    zip.updateFile('word/document.xml', Buffer.from(xml.replace(run, '').replace(/(>cell<\/w:t><\/w:r>)/, `$1${run}`), 'utf8'));
    const moved = new DocxParser(zip.toBuffer());
    const md = convertAstToMarkdown(await moved.getAST(), moved);
    expect(rows(md)[2]).toMatch(/cell\[\^\w+\]/);
    expect(md).toContain('The source.');
  });

  it('writes strikethrough in a paragraph too, neighbouring runs as one span, and text with a tilde comes back as it was', async () => {
    const md = await exported('Was ~~**old** and gone~~ now.\n\nAbout ~5 to ~10 and a ~~ b.\n');
    expect(md).toContain('Was ~~**old** and gone~~ now.');
    const again = await exported(md);
    expect(again).toContain(md.trim().split('\n').filter((line) => line.startsWith('About'))[0]);
    expect(again).not.toContain('~~5');
  });

  it('keeps tildes that stand in the text as text', async () => {
    const md = await exported('A \\~\\~b\\~\\~ and \\~c\\~ here.\n\n| \\~\\~d\\~\\~ |\n|---|\n| about ~5 |\n');
    const parser = DocxParser.createNewDocument('blank');
    await composeDocument(parser, md);
    const xml = parser.readDocumentXml();
    expect(xml).not.toContain('w:strike');
    const text = [...xml.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('');
    expect(text).toContain('A ~~b~~ and ~c~ here.');
    expect(text).toContain('~~d~~');
    expect(md).toContain('about ~5');
  });

  it('keeps the marks of a footnote, with the target of its link', async () => {
    const note = 'See **the** *report* at [site](https://example.com/) with `code`, H<sub>2</sub>O and ~~old~~.';
    const md = await exported(`Fact.[^1]\n\n[^1]: ${note}\n`);
    expect(md.split('\n').find((line) => line.startsWith('[^'))).toBe(`[^1]: ${note}`);
  });
});
