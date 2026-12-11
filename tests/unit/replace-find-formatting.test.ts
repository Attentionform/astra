/**
 * Replace with `find` keeps the formatting of the text around the change. When the found text spans runs with different formatting, only
 * the characters that change are rewritten: text that stays keeps its runs, a changed character takes the formatting of the one it
 * replaces, and an inserted one that of the character before (at the start of a paragraph, the one after). A tracked edit marks only the
 * characters that change. The whole match used to be deleted and inserted again with the formatting of its first character.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, composeDocument } from '../../packages/engine/src/internal';

const props = (f: string) => `<w:rPr>${f.includes('B') ? '<w:b/>' : ''}${f.includes('I') ? '<w:i/>' : ''}${f.includes('U') ? '<w:u w:val="single"/>' : ''}</w:rPr>`;
const r = (text: string, f = '') => `<w:r>${props(f)}<w:t xml:space="preserve">${text}</w:t></w:r>`;

async function withParagraph(inner: string) {
  const parser = DocxParser.createNewDocument('blank');
  await composeDocument(parser, 'Intro.\n');
  const zip = new AdmZip(parser.rezip());
  zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace(/<w:sectPr\b/, `<w:p>${inner}</w:p><w:sectPr`)));
  const reopened = new DocxParser(zip.toBuffer());
  return { parser: reopened, engine: new OperationEngine(await reopened.getAST(), reopened) };
}

/** The runs of the paragraph that holds `marker`, as `text:flags`, with deleted text as `-text` and inserted text as `+text`. */
function runsOf(xml: string, marker: string): string[] {
  const paragraph = (xml.match(/<w:p\b[^>]*>[^]*?<\/w:p>/g) ?? []).find((p) => p.replace(/<[^>]+>/g, '').includes(marker) || p.includes(`>${marker}<`))!;
  const out: string[] = [];
  const re = /<w:(ins|del)\b[^>]*>([^]*?)<\/w:\1>|<w:r\b[^>]*>([^]*?)<\/w:r>/g;
  for (let m = re.exec(paragraph); m; m = re.exec(paragraph)) {
    const kind = m[1];
    const runs = kind ? m[2].match(/<w:r\b[^>]*>[^]*?<\/w:r>/g) ?? [] : [m[0]];
    for (const run of runs) {
      const text = [...run.matchAll(/<w:(?:t|delText)\b[^>]*>([^<]*)</g)].map((t) => t[1]).join('');
      if (!text) continue;
      const flags = `${/<w:b\/>/.test(run) ? 'B' : ''}${/<w:i\/>/.test(run) ? 'I' : ''}${/<w:u\b/.test(run) ? 'U' : ''}`;
      out.push(`${kind === 'ins' ? '+' : kind === 'del' ? '-' : ''}${text}${flags ? `:${flags}` : ''}`);
    }
  }
  return out;
}

async function replace(inner: string, find: string, text: string, extra: Record<string, unknown> = {}) {
  const { parser, engine } = await withParagraph(inner);
  const result = await engine.executeBatch({ operations: [{ action: 'replace', target: 'document', find, text, ...extra }] as never });
  expect(result.success, JSON.stringify(result.errors)).toBe(true);
  return parser.readDocumentXml();
}

describe('replace with find keeps the formatting around the change', () => {
  it('R1: the replaced word keeps its bold and underline', async () => {
    const xml = await replace(r('Laws of the ') + r('State of ') + r('New York', 'BU') + r('.'), 'State of New York', 'State of Delaware');
    expect(runsOf(xml, 'Delaware')).toEqual(['Laws of the ', 'State of ', 'Delaware:BU', '.']);
  });

  it('R2: a tracked replace marks only the changed word', async () => {
    const xml = await replace(r('Laws of the ') + r('State of ') + r('New York', 'BU') + r('.'), 'State of New York', 'State of Delaware', { trackChanges: true });
    expect(runsOf(xml, 'Delaware')).toEqual(['Laws of the ', 'State of ', '-New York:BU', '+Delaware:BU', '.']);
  });

  it('R3: removing the first word leaves the plain word after it plain', async () => {
    const xml = await replace(r('Signed in ') + r('New York', 'B') + r(' City') + r(' today.'), 'New York City', 'York City');
    expect(runsOf(xml, 'today')).toEqual(['Signed in ', 'York:B', ' City', ' today.']);
  });

  it('R4: a changed number keeps the bold and italic of the number', async () => {
    const xml = await replace(r('Payment: ') + r('Net') + r(' ', 'B') + r('30', 'BI') + r(' days', 'B'), 'Net 30 days', 'Net 45 days');
    expect(runsOf(xml, 'days')).toEqual(['Payment: ', 'Net', ' :B', '45:BI', ' days:B']);
  });

  it('R5: each part keeps its own formatting', async () => {
    const xml = await replace(r('Pay ') + r('ACME', 'B') + r(' Corp', 'I') + r(' now.'), 'ACME Corp', 'ACME Inc');
    expect(runsOf(xml, 'now')).toEqual(['Pay ', 'ACME:B', ' :I', 'Inc:I', ' now.']);
  });

  it('a phrase that shares only a space with the new one is one tracked replacement', async () => {
    const xml = await replace(r('Signed by ') + r('John Smith', 'B') + r('.'), 'John Smith', 'Jane Doe', { trackChanges: true });
    expect(runsOf(xml, 'Jane')).toEqual(['Signed by ', '-John Smith:B', '+Jane Doe:B', '.']);
  });

  it('text inserted at the start of a paragraph takes the formatting of the character after it', async () => {
    const xml = await replace(r('Bold', 'B') + r(' start and the rest.'), 'Bold start', 'Very Bold start');
    expect(runsOf(xml, 'rest')[0]).toBe('Very :B');
    expect(runsOf(xml, 'rest').join('|')).toContain('Bold:B');
  });

  it('a field inside the match stays when only the text around it changes', async () => {
    const field =
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>4</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
    const xml = await replace(r('See page ') + field + r(' for details.'), 'See page 4 for details', 'Read page 4 for details');
    expect(xml).toContain('<w:instrText xml:space="preserve"> PAGE </w:instrText>');
    expect(runsOf(xml, 'details').join('')).toContain('Read page ');
  });

  it('a link inside the match stays when only the text around it changes', async () => {
    const link = `<w:hyperlink w:anchor="terms">${r('our terms', 'U')}</w:hyperlink>`;
    const xml = await replace(r('Read ') + link + r(' today.'), 'Read our terms today', 'Read our terms now');
    expect(xml).toMatch(/<w:hyperlink w:anchor="terms">[^]*our terms[^]*<\/w:hyperlink>/);
    expect(xml.replace(/<[^>]+>/g, '')).toContain('Read our terms now.');
  });
});

describe('the other paths that replace part of a paragraph (F2)', () => {
  it('filling a bold placeholder keeps the bold and drops the placeholder style', async () => {
    const placeholder = '<w:r><w:rPr><w:rStyle w:val="Placeholder"/><w:b/></w:rPr><w:t>[Client]</w:t></w:r>';
    const xml = await replace(r('Prepared for ') + placeholder, '[Client]', 'Acme Corp');
    const run = xml.match(/<w:r\b[^>]*>(?:(?!<\/w:r>)[^])*Acme Corp(?:(?!<\/w:r>)[^])*<\/w:r>/)![0];
    expect(run).toContain('<w:b/>');
    expect(run).not.toContain('Placeholder');
  });

  it('a replace through a cell address keeps the formatting of each part', async () => {
    const parser = DocxParser.createNewDocument('blank');
    await composeDocument(parser, 'Intro.\n\n| Party | Seat |\n|---|---|\n| Acme | Here |\n');
    const zip = new AdmZip(parser.rezip());
    const xml0 = zip.readAsText('word/document.xml').replace(/<w:r>((?:(?!<\/w:r>)[^])*?)<w:t>Acme<\/w:t><\/w:r>/, `${r('State of ')}${r('New York', 'BU')}`);
    zip.updateFile('word/document.xml', Buffer.from(xml0));
    const reopened = new DocxParser(zip.toBuffer());
    const engine = new OperationEngine(await reopened.getAST(), reopened);
    const result = await engine.executeBatch({ operations: [{ action: 'replace', target: 'document', find: 'State of New York', text: 'State of Delaware' }] as never });
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    expect(runsOf(reopened.readDocumentXml(), 'Delaware')).toEqual(['State of ', 'Delaware:BU']);
  });
});
