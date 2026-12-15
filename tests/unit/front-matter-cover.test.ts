/** Front matter at the top of the Markdown fills the cover of a document (U8, UX-8). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser } from '../../packages/engine/src/parser';
import { composeDocument } from '../../packages/engine/src/compose/markdown';
import { readFrontMatter } from '../../packages/engine/src/compose/front-matter';

const COVER = '---\ntitle: Q3 Review\nsubtitle: "Operations: and finance"\nclient: Board of directors\nauthor: Finance team\ndate: 11 December 2026\n---\n';

async function compose(template: string, markdown: string) {
  const parser = DocxParser.createNewDocument(template as never);
  const result = await composeDocument(parser, markdown);
  expect(result.errors).toEqual([]);
  const xml = new AdmZip(parser.rezip()).readAsText('word/document.xml');
  const paragraphs = [...xml.matchAll(/<w:p[ >].*?<\/w:p>/gs)].map((m) => ({
    text: [...m[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((t) => t[1]).join(''),
    style: /<w:pStyle w:val="([^"]+)"/.exec(m[0])?.[1],
  }));
  const left = (result.placeholdersRemaining ?? []).map((p) => p.text);
  return { result, paragraphs, texts: paragraphs.map((p) => p.text), left, parser };
}

describe('front matter', () => {
  it('is name: value lines between two --- lines at the top, and nothing else', () => {
    expect([...readFrontMatter(COVER)!.values.keys()]).toEqual(['title', 'subtitle', 'client', 'author', 'date']);
    expect(readFrontMatter(COVER)!.values.get('subtitle')).toBe('Operations: and finance');
    expect(readFrontMatter('---\n\nSome words.\n\n---\n')).toBeNull();
    expect(readFrontMatter('text\n---\na: b\n---\n')).toBeNull();
    expect(readFrontMatter('---\na: b\n---\nbody\n')!.body).toBe('\n\n\nbody\n');
  });

  it('fills the cover of a report', async () => {
    const { texts, left } = await compose('report', `${COVER}\n## Summary\n\nSales rose.\n`);
    for (const value of ['Q3 Review', 'Operations: and finance', 'Board of directors', 'Finance team', '11 December 2026']) expect(texts).toContain(value);
    expect(left.join(' ')).not.toMatch(/Report title|Subtitle|Client|Author|\[Date\]/);
    expect(texts.join(' ')).not.toContain('title:');
  });

  it('keeps a # heading as a heading, with its level, when front matter gives the title', async () => {
    const { paragraphs } = await compose('report', `${COVER}\n# Summary\n\n## Detail\n`);
    expect(paragraphs.find((p) => p.text === 'Summary')!.style).toBe('Heading1');
    expect(paragraphs.find((p) => p.text === 'Detail')!.style).toBe('Heading2');
  });

  it('takes any placeholder name, and says which names it did not find', async () => {
    const { texts, result } = await compose('memo', '---\nrecipient: Priya\nsender: Sam\nbudget: 9\n---\n\nThe plan is ready.\n');
    expect(texts.join(' ')).toContain('Priya');
    expect(texts.join(' ')).toContain('Sam');
    expect(result.warnings.join(' ')).toMatch(/budget/);
    expect(result.warnings.join(' ')).not.toMatch(/recipient|sender/);
  });

  it('gives the date to the cover and leaves the signature date of a proposal', async () => {
    const { left } = await compose('proposal', `---\ndate: 1 May 2027\n---\n\n## Scope\n\nWork.\n`);
    expect(left.filter((t) => t === '[Date]').length).toBeGreaterThan(0);
  });

  it('alone, fills the cover and leaves the sample body to be replaced later', async () => {
    const { left, texts } = await compose('report', COVER);
    expect(texts).toContain('Board of directors');
    expect(left.join(' ')).toContain('[Summarise');
  });

  it('names the author of the file', async () => {
    const { parser } = await compose('report', `${COVER}\nText.\n`);
    const core = new AdmZip(parser.rezip()).readAsText('docProps/core.xml');
    expect(core).toContain('<dc:creator>Finance team</dc:creator>');
    expect(core).toContain('<dc:title>Q3 Review</dc:title>');
  });

  it('gives the document its title when the document has no cover', async () => {
    const { parser, result } = await compose('blank', '---\ntitle: Notes\nclient: Acme\n---\n\nText.\n');
    expect(new AdmZip(parser.rezip()).readAsText('docProps/core.xml')).toContain('<dc:title>Notes</dc:title>');
    expect(result.warnings.join(' ')).toMatch(/client/);
  });
});

describe('the cover names mean the same in every template (customer test)', () => {
  it.each([
    ['letter', 'client: Ms. Rao\nauthor name: Dev Shah', ['Ms. Rao', 'Dev Shah']],
    ['memo', 'client: Ms. Rao\nauthor: Dev Shah', ['Ms. Rao', 'Dev Shah']],
    ['invoice', 'recipient: Ms. Rao\nowner: Dev Shah', ['Ms. Rao', 'Dev Shah']],
    ['report', 'client: Ms. Rao\nauthor: Dev Shah', ['Ms. Rao', 'Dev Shah']],
    ['proposal', 'client: Ms. Rao\nauthor: Dev Shah', ['Ms. Rao', 'Dev Shah']],
    ['technical-spec', 'author: Dev Shah', ['Dev Shah']],
    ['research-paper', 'author: Dev Shah', ['Dev Shah']],
    ['novel', 'author: Dev Shah', ['Dev Shah']],
  ])('%s takes %j', async (template, front, expected) => {
    const parser = DocxParser.createNewDocument(template as never);
    const result = await composeDocument(parser, `---\n${front}\n---\nBody.\n`);
    expect(result.errors).toEqual([]);
    expect(result.warnings.join(' ')).not.toContain('front matter');
    const xml = new AdmZip(parser.rezip()).readAsText('word/document.xml');
    for (const value of expected) expect(xml).toContain(value);
  });
});
