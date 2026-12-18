/**
 * The footer of every template but the novel reads "Page X of Y", with X restarting at 1 after the cover. Word and LibreOffice both
 * compute `PAGEREF` to a bookmark in the last paragraph, and that counts the pages the way the numbers run; `SECTIONPAGES` is computed
 * by Word only (LibreOffice printed "Page 2 of 1"). The bookmark `_AstraEnd` stays in the last paragraph of the body when content is added.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, composeDocument } from '../../packages/engine/src/internal';

const footerXml = (buf: Buffer): string => {
  const zip = new AdmZip(buf);
  return zip.getEntries().filter((e) => /^word\/footer\d*\.xml$/.test(e.entryName)).map((e) => e.getData().toString('utf8')).join('\n');
};

/** The text of the last body paragraph that holds the end bookmark, and whether it is the last paragraph of the body. */
function endBookmark(xml: string): { count: number; inLastParagraph: boolean } {
  const body = xml.slice(xml.indexOf('<w:body>'));
  const paragraphs = body.match(/<w:p\b[^>]*>[^]*?<\/w:p>|<w:p\b[^>]*\/>/g) ?? [];
  const holders = paragraphs.filter((p) => p.includes('w:name="_AstraEnd"'));
  return { count: holders.length, inLastParagraph: holders.length === 1 && paragraphs[paragraphs.length - 1] === holders[0] };
}

describe.each(['report', 'proposal', 'technical-spec', 'research-paper', 'research-paper-two-column', 'newsletter', 'memo', 'invoice'])('%s footer', (template) => {
  it('counts the pages with PAGEREF to the end bookmark, not SECTIONPAGES', () => {
    const parser = DocxParser.createNewDocument(template as never);
    const footer = footerXml(parser.rezip());
    expect(footer).toContain('PAGEREF _AstraEnd');
    expect(footer).not.toContain('SECTIONPAGES');
    expect(endBookmark(parser.readDocumentXml())).toEqual({ count: 1, inLastParagraph: true });
  });

  it('keeps the bookmark through a compose and moves it to the new last paragraph when content is appended', async () => {
    const parser = DocxParser.createNewDocument(template as never);
    expect((await composeDocument(parser, '# T\n\n## One\n\nText.\n')).success).toBe(true);
    expect(endBookmark(new AdmZip(parser.rezip()).readAsText('word/document.xml')).inLastParagraph).toBe(true);
    expect((await composeDocument(parser, '## Two\n\nMore text after the first compose.\n')).success).toBe(true);
    const saved = new AdmZip(parser.rezip()).readAsText('word/document.xml');
    expect(endBookmark(saved)).toEqual({ count: 1, inLastParagraph: true });
    expect(saved.lastIndexOf('More text after the first compose.')).toBeLessThan(saved.indexOf('_AstraEnd'));
  });
});

describe('the novel', () => {
  it('has no page count, so no end bookmark and no NUMPAGES', () => {
    const parser = DocxParser.createNewDocument('novel');
    expect(footerXml(parser.rezip())).not.toContain('NUMPAGES');
    expect(endBookmark(parser.readDocumentXml()).count).toBe(0);
  });
});
