/** A document-wide `replace` changes what Word's Replace All changes: body, headers, footers, footnotes and endnotes. */
import AdmZip from 'adm-zip';
import { describe, expect, it } from 'vitest';
import { Document } from '../src/index';

type Doc = Awaited<ReturnType<typeof Document.create>>;
const body = (doc: Doc) => doc.ast.sections.flatMap((section) => section.nodes);
const parts = async (doc: Doc) => {
  const zip = new AdmZip(await doc.toBuffer());
  return Object.fromEntries(zip.getEntries().filter((e) => /word\/(document|header\d+|footer\d+|footnotes|endnotes)\.xml$/.test(e.entryName)).map((e) => [e.entryName.slice(5).replace(/\d*\.xml$/, ''), zip.readAsText(e.entryName)]));
};
const text = (xml: string) => [...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('');
const everywhere = { action: 'replace', target: 'document', find: 'Acme', text: 'Globex', all: true };

async function start(markdown = 'Acme body\n\n| A | B |\n|---|---|\n| Acme cell | d |\n'): Promise<Doc> {
  const doc = await Document.create({ markdown });
  const first = body(doc)[0]!.id;
  await doc.batch([
    { action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Acme header' },
    { action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'Acme footer' },
    { action: 'footnote', anchor: first, text: 'Acme footnote' },
    { action: 'endnote', anchor: first, text: 'Acme endnote' },
  ] as never);
  return Document.open(await doc.toBuffer());
}
const counts = async (doc: Doc, word: string) => Object.fromEntries(Object.entries(await parts(doc)).map(([name, xml]) => [name, text(xml).split(word).length - 1]));
const each = (n: number) => ({ document: 2 * n, header: n, footer: n, footnotes: n, endnotes: n });

describe('replace in the whole document', () => {
  it('changes body, table, header, footer, footnote and endnote, and says where', async () => {
    const doc = await start();
    const result = await doc.batch([everywhere] as never);
    expect(await counts(doc, 'Globex')).toEqual(each(1));
    expect(await counts(doc, 'Acme')).toEqual(each(0));
    expect(result.warnings.join(' ')).toMatch(/Replaced 6 occurrences/);
    expect(result.warnings.join(' ')).toMatch(/header, footer, footnote and endnote/);
    expect(doc.ast.metadata.headerText).toBe('Globex header');
    expect(await counts(await Document.open(await doc.toBuffer()), 'Globex')).toEqual(each(1));
  });

  it('finds text that only a header holds', async () => {
    const doc = await start();
    await doc.batch([{ ...everywhere, find: 'Acme header', text: 'Top', all: false }] as never);
    expect((await counts(doc, 'Top'))['header']).toBe(1);
  });

  it('asks which one when the body and a header both hold the text, and counts the body first', async () => {
    const doc = await start('Acme body\n');
    await expect(doc.batch([{ ...everywhere, all: false }] as never)).rejects.toThrow(/occurs 5 times/);
    await doc.batch([{ ...everywhere, all: false, occurrence: 1 }] as never);
    expect(await counts(doc, 'Globex')).toEqual({ document: 1, header: 0, footer: 0, footnotes: 0, endnotes: 0 });
  });

  it('tracks the change in every part', async () => {
    const doc = await start();
    await doc.batch([{ ...everywhere, trackChanges: true }] as never);
    for (const [name, xml] of Object.entries(await parts(doc))) expect(xml, name).toMatch(/<w:ins [\s\S]*<w:del |<w:del [\s\S]*<w:ins /);
  });

  it('leaves every part as it was after a dry run and after a failed batch', async () => {
    const doc = await start();
    const before = await parts(doc);
    await doc.batch([everywhere] as never, { dryRun: true });
    await doc.batch([everywhere, { action: 'replace', target: 'no-such-id', text: 'x' }] as never).catch(() => undefined);
    expect(await parts(doc)).toEqual(before);
  });

  it('includes header, footer, footnote and endnote paragraphs in dry-run preview', async () => {
    const doc = await start();
    const before = await parts(doc);
    const result = await doc.batch([everywhere] as never, { dryRun: true });
    const preview = result.preview ?? [];
    for (const word of ['header', 'footer', 'footnote', 'endnote']) {
      expect(preview.some((item) => item.before?.trim() === `Acme ${word}` && item.after?.trim() === `Globex ${word}`), word).toBe(true);
    }
    expect(preview.some((item) => item.before === 'Acme body' && item.after === 'Globex body')).toBe(true);
    expect(await parts(doc)).toEqual(before);
  });

  it('changes the words of a paragraph that also holds a chart, by document and by its id', async () => {
    const made = await Document.create({ markdown: 'Acme words\n' });
    await made.batch([{ action: 'chart', operation: 'insert', anchor: 'end', chartType: 'bar', title: 'T', categories: ['x'], series: [{ name: 's', values: [1] }] }] as never);
    const zip = new AdmZip(await made.toBuffer());
    const xml = zip.readAsText('word/document.xml');
    const drawing = /<w:drawing[\s\S]*?<\/w:drawing>/.exec(xml)![0];
    const moved = xml.replace(/<w:p[ >](?:(?!<\/w:p>)[\s\S])*?<w:drawing[\s\S]*?<\/w:p>/, '').replace('>Acme words</w:t></w:r>', `>Acme words</w:t></w:r><w:r>${drawing}</w:r>`);
    zip.updateFile('word/document.xml', Buffer.from(moved));

    const doc = await Document.open(zip.toBuffer());
    const holder = body(doc)[0]!;
    expect(holder.type).toBe('chart');
    await doc.batch([everywhere] as never);
    expect(text((await parts(doc))['document']!)).toContain('Globex words');
    await doc.batch([{ action: 'replace', target: holder.id, find: 'Globex', text: 'Initech' }] as never);
    expect(text((await parts(doc))['document']!)).toContain('Initech words');
    expect((await parts(doc))['document']).toContain('<w:drawing');
  });

  it('changes a table inside a table, as Word does', async () => {
    const made = await Document.create({ markdown: 'x\n' });
    const zip = new AdmZip(await made.toBuffer());
    const p = (words: string) => `<w:p><w:r><w:t>${words}</w:t></w:r></w:p>`;
    const table = (inner: string) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${inner}</w:tc></w:tr></w:tbl>`;
    const content = table(`${p('Acme outer')}${table(`${p('Acme inner')}${table(p('Acme deepest'))}${p('end')}`)}${p('end')}`);
    zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace(/<w:body>[\s\S]*?(<w:sectPr)/, `<w:body>${content}$1`)));
    const doc = await Document.open(zip.toBuffer());
    const result = await doc.batch([everywhere] as never);
    expect(result.warnings.join(' ')).toMatch(/Replaced 3 occurrences/);
    expect(text((await parts(doc))['document']!)).not.toContain('Acme');
    expect((await doc.validate()).valid).toBe(true);
  });

  it('writes inline Markdown in every part', async () => {
    const doc = await start();
    await doc.batch([{ ...everywhere, text: '**Globex**', markdown: true }] as never);
    expect(await counts(doc, 'Globex')).toEqual(each(1));
    for (const [name, xml] of Object.entries(await parts(doc))) expect(xml, name).not.toMatch(/[\uE000-\uE002]|\*\*/);
  });

  it.each(['the whole document', 'a header paragraph'])('refuses a Markdown link that a header would take, for %s', async (kind) => {
    const doc = await start();
    const before = await parts(doc);
    const header = /w14:paraId="([0-9A-F]+)"/.exec(before['header']!)![1]!;
    const op = { ...everywhere, ...(kind === 'a header paragraph' ? { target: header } : {}), text: '[Globex](https://example.com)', markdown: true };
    await expect(doc.batch([op] as never)).rejects.toThrow(/link cannot be written into word\/header/);
    expect(await parts(doc)).toEqual(before);
    expect((await doc.validate()).valid).toBe(true);
  });

  it('lets a Markdown link be written when only the body holds the text', async () => {
    const doc = await start();
    await doc.batch([{ ...everywhere, find: 'Acme body', text: '[Globex](https://example.com)', markdown: true, all: false }] as never);
    expect((await doc.validate()).valid).toBe(true);
    expect((await parts(doc))['document']).toContain('w:hyperlink');
  });
});
