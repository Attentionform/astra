import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../src/index';
import { listTemplates } from '../src/templates/catalog';

const TEMPLATE = 'research-paper-two-column';

async function parts(doc: Document): Promise<{ document: string; styles: string; settings: string }> {
  const zip = new AdmZip(await doc.toBuffer());
  return { document: zip.readAsText('word/document.xml'), styles: zip.readAsText('word/styles.xml'), settings: zip.readAsText('word/settings.xml') };
}

/** The column count of each section, in order. */
const columns = (document: string): number[] => [...document.matchAll(/<w:sectPr\b.*?<\/w:sectPr>/gs)].map((s) => Number(/<w:cols\b[^>]*w:num="(\d+)"/.exec(s[0])?.[1] ?? 1));

describe('the two-column research paper', () => {
  it('is listed beside the one-column one', async () => {
    expect((await listTemplates()).map((t) => t.name)).toEqual(expect.arrayContaining(['research-paper', TEMPLATE]));
  });

  it('sets the title block across the page and the rest in two columns', async () => {
    const { document, styles, settings } = await parts(await Document.create({ template: TEMPLATE }));
    expect(columns(document)).toEqual([1, 2]);
    expect(document.indexOf('[Author names]')).toBeLessThan(document.indexOf('<w:sectPr'));
    expect(document.indexOf('<w:sectPr')).toBeLessThan(document.indexOf('ABSTRACT'));
    expect(document).not.toMatch(/<w:ind w:left="[1-9]\d{2,}"/);
    expect(settings).toContain('<w:autoHyphenation');
    const style = (id: string): string => new RegExp(`<w:style [^>]*w:styleId="${id}">.*?</w:style>`, 's').exec(styles)![0];
    expect(style('BodyText')).toContain('<w:sz w:val="20"/>');
    expect(style('Normal')).toContain('<w:jc w:val="both"/>');
    // A title or a heading is never broken in the middle of a word.
    for (const id of ['Title', 'Heading1', 'Heading2']) expect(style(id)).toContain('<w:suppressAutoHyphens/>');
  });

  it('keeps the columns when Markdown replaces the sample body', async () => {
    const doc = await Document.create({ template: TEMPLATE, markdown: '---\ntitle: A Study\nauthors: Dev Shah\n---\n\n# Background\n\nText.\n\n## Prior work\n\nMore.' });
    const { document } = await parts(doc);
    expect(columns(document)).toEqual([1, 2]);
    expect(document).toContain('A Study');
    expect(document).not.toContain('State the problem');
    expect(document.indexOf('<w:sectPr')).toBeLessThan(document.indexOf('Background'));
    expect(/<w:p\b(?:(?!<\/w:p>).)*?Background/s.exec(document)![0]).toContain('<w:numPr>');
  });
});
