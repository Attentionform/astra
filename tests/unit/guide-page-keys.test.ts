/**
 * The header, footer and page size keys of a style guide (A19): `## Header` and `## Footer` with `Left`, `Center` and `Right`, the tokens
 * `{title}`, `{page}`, `{pages}` and `{date}`, and `Page Size` under `## Layout`.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import '../../packages/engine/src/operation-engine'; // a template recipe runs on the engine
import { DocxParser } from '../../packages/engine/src/parser';
import { parseStyleGuide } from '../../packages/engine/src/style-guide/parser';

const guide = (body: string) => parseStyleGuide(`# Style Guide: T\n\n${body}\n`);

const make = (body: string, template = 'blank', page?: { size?: string }) =>
  DocxParser.createNewDocument(template, { guide: guide(body).config, ...(page ? { page } : {}) });

/** The parts that the body and section references point at, by kind: the XML of each default header or footer, in section order. */
function parts(parser: DocxParser, kind: 'header' | 'footer'): string[] {
  const zip = new AdmZip(parser.rezip());
  const rels = zip.readAsText('word/_rels/document.xml.rels');
  const body = zip.readAsText('word/document.xml');
  return [...body.matchAll(new RegExp(`<w:${kind}Reference[^>]*w:type="default"[^>]*r:id="([^"]+)"`, 'g'))].map((m) => {
    const target = new RegExp(`Id="${m[1]}"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="${m[1]}"`).exec(rels)!;
    return zip.readAsText(`word/${target[1] ?? target[2]}`);
  });
}

const textOf = (xml: string): string => [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:tab\/>/g)].map((m) => m[1] ?? '\t').join('');
const fieldsOf = (xml: string): string[] => [...xml.matchAll(/<w:instrText[^>]*>([^<]*)<\/w:instrText>/g)].map((m) => m[1].trim());

describe('header and footer keys of a style guide', () => {
  it('reads the keys, with no warning', () => {
    const read = guide('## Header\n- Left: Acme Ltd\n- Right: {title}\n\n## Footer\n- Center: Page {page} of {pages}\n- Right: {date}');
    expect(read.warnings).toEqual([]);
    expect(read.config.header).toEqual({ left: 'Acme Ltd', right: '{title}' });
    expect(read.config.footer).toEqual({ center: 'Page {page} of {pages}', right: '{date}' });
  });

  it('a guide with only a Footer section is not reported as having no section', () => {
    expect(guide('## Footer\n- Left: Confidential').warnings).toEqual([]);
    expect(guide('## Charts\n- Font Size: 10').warnings).toEqual([]);
  });

  it('says which tokens exist when a token is unknown', () => {
    const read = guide('## Footer\n- Left: {company}');
    expect(read.warnings.join('\n')).toMatch(/\{company\}.*\{title\}, \{page\}, \{pages\} and \{date\}/);
  });

  it('writes the header and footer of a blank document, with live fields', () => {
    const parser = make('## Header\n- Left: Acme Ltd\n- Right: {title}\n\n## Footer\n- Center: Page {page} of {pages}\n- Right: {date}');
    const [header] = parts(parser, 'header');
    const [footer] = parts(parser, 'footer');
    expect(textOf(header)).toContain('Acme Ltd\t');
    expect(fieldsOf(header)).toEqual(['TITLE']);
    expect(fieldsOf(footer)).toEqual(['PAGE', 'PAGEREF _AstraEnd \\* ARABIC', 'CREATEDATE \\@ "d MMMM yyyy"']);
    // Center and right positions come from the page: Letter with 1 in margins is 9360 twips of text.
    expect(footer).toContain('w:val="center" w:pos="4680"');
    expect(footer).toContain('w:val="right" w:pos="9360"');
  });

  it('the page count has its end bookmark in the last paragraph of the body', () => {
    const zip = new AdmZip(make('## Footer\n- Right: {pages}').rezip());
    const body = zip.readAsText('word/document.xml');
    expect(body.match(/w:name="_AstraEnd"/g)).toHaveLength(1);
  });

  it('replaces the footer of a template, on the pages after the cover only', () => {
    const parser = make('## Footer\n- Left: Confidential\n- Right: {page}', 'report');
    // The cover has a footer and a header of its own that are one point high and empty (they keep the edge of the page free in Word).
    const footers = parts(parser, 'footer').filter((xml) => textOf(xml) !== '');
    expect(footers).toHaveLength(1);
    expect(textOf(footers[0])).toContain('Confidential');
    expect(textOf(footers[0])).not.toContain('Page ');
    // The header that the guide says nothing about stays.
    expect(parts(parser, 'header').map(fieldsOf).filter((f) => f.length > 0)).toEqual([['STYLEREF "Document Title"']]);
    const body = new AdmZip(parser.rezip()).readAsText('word/document.xml');
    const cover = /<w:sectPr>.*?<\/w:sectPr>/s.exec(body)![0];
    // The cover keeps its own empty parts: the guide's footer is not on it.
    expect(cover).toContain('Reference');
    expect(parts(parser, 'footer')[0]).not.toContain('Confidential');
  });

  it('says so when a footer of the guide drops the page numbers of a template', () => {
    expect(make('## Footer\n- Left: Confidential', 'report').newDocumentWarnings.join('\n')).toMatch(/numbered the pages.*\{page\}/i);
    expect(make('## Footer\n- Left: {page}', 'report').newDocumentWarnings).toEqual([]);
  });
});

describe('Page Size of a style guide', () => {
  const widthOf = (parser: DocxParser): string => /<w:pgSz w:w="(\d+)"/.exec(new AdmZip(parser.rezip()).readAsText('word/document.xml'))![1];

  it('sets the paper of a new document', () => {
    const read = guide('## Layout\n- Page Size: A4');
    expect(read.warnings).toEqual([]);
    expect(widthOf(make('## Layout\n- Page Size: A4'))).toBe('11906');
  });

  it('a page size that the caller gives wins', () => {
    expect(widthOf(make('## Layout\n- Page Size: A4', 'blank', { size: 'Letter' }))).toBe('12240');
  });

  it('says what a wrong page size is', () => {
    const read = guide('## Layout\n- Page Size: huge');
    expect(read.warnings.join('\n')).toMatch(/Page Size 'huge'/);
    expect(read.config.layout.pageSize).toBeUndefined();
  });
});
