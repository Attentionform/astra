/**
 * When the leading `#` of the Markdown fills the title of a template, the body keeps a Heading 1: every other heading moves up one level
 * (`##` gives Heading 1, `###` Heading 2, `####` Heading 3). Where the `#` does not fill a title (the blank document, or Markdown without a
 * leading `#`), the levels stay as written.
 */
import { describe, it, expect } from 'vitest';
import { DocxParser, composeDocument } from '../../packages/engine/src/internal';

/** The style of each paragraph that holds one of the given texts, in the order given. */
async function stylesOf(template: string, markdown: string, texts: string[]): Promise<string[]> {
  const parser = DocxParser.createNewDocument(template as never);
  const result = await composeDocument(parser, markdown);
  expect(result.success, JSON.stringify(result.errors)).toBe(true);
  const xml = parser.readDocumentXml();
  return texts.map((text) => {
    const paragraph = (xml.match(/<w:p\b[^>]*>[^]*?<\/w:p>/g) ?? []).find((p) => p.replace(/<[^>]+>/g, '') === text);
    return paragraph?.match(/<w:pStyle w:val="([^"]+)"/)?.[1] ?? 'none';
  });
}

const BODY = '# Q3 review\n\n## Summary\n\nSales rose.\n\n### Regions\n\nCentral led.\n\n#### North\n\nSteady.\n';

describe('heading levels when the first # fills the title', () => {
  for (const template of ['report', 'proposal', 'technical-spec', 'research-paper', 'novel', 'newsletter', 'letter', 'memo']) {
    it(`${template}: ## is Heading 1, ### Heading 2, #### Heading 3`, async () => {
      expect(await stylesOf(template, BODY, ['Summary', 'Regions', 'North'])).toEqual(['Heading1', 'Heading2', 'Heading3']);
    });
  }

  it('a second # in the body stays Heading 1', async () => {
    expect(await stylesOf('report', '# Q3 review\n\n## Summary\n\nText.\n\n# Appendix\n\nMore.\n', ['Summary', 'Appendix'])).toEqual(['Heading1', 'Heading1']);
  });

  it('##### after a title is refused with the levels that work', async () => {
    const parser = DocxParser.createNewDocument('report');
    await expect(composeDocument(parser, '# T\n\n##### Too deep\n')).rejects.toThrow(/levels 1-4 only, because the first # is the title/);
  });
});

describe('heading levels stay as written where no title is filled', () => {
  it('blank: # is Heading 1 and ## Heading 2', async () => {
    expect(await stylesOf('blank', '# Q3 review\n\n## Summary\n\nSales rose.\n', ['Q3 review', 'Summary'])).toEqual(['Heading1', 'Heading2']);
  });

  it('report without a leading #: ## stays Heading 2', async () => {
    expect(await stylesOf('report', 'Intro line.\n\n## Summary\n\nSales rose.\n', ['Summary'])).toEqual(['Heading2']);
  });

  it('invoice has no title slot: # is Heading 1 and ## Heading 2', async () => {
    expect(await stylesOf('invoice', '# Q3 review\n\n## Summary\n\nSales rose.\n', ['Q3 review', 'Summary'])).toEqual(['Heading1', 'Heading2']);
  });

  it('blank: #### is still refused', async () => {
    const parser = DocxParser.createNewDocument('blank');
    await expect(composeDocument(parser, '# T\n\n#### Deep\n')).rejects.toThrow(/levels 1-3 only/);
  });
});
