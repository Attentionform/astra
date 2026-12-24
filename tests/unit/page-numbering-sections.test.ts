/** Page numbers that start again in a later section, with `{pages}` counting the pages of the numbering it is in (C10). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { inEveryLayer } from '../helpers/layers';
import { withAdvice } from '../helpers/advice';

const para = (text: string): object => ({ action: 'insert', type: 'paragraph', anchor: 'end', text, id: text });
const newSection: object = { action: 'insert', type: 'sectionBreak', anchor: 'end' };
const restart: object = { action: 'pageSetup', sectionIndex: 2, pageNumberStart: 1 };
const footer = (sectionIndex: number, text: string, more: object = {}): object => ({ action: 'headerFooter', operation: 'set', targetType: 'footer', text, sectionIndex, ...more });
const two = [para('front'), newSection, para('body')];

const zipOf = async (doc: Document): Promise<AdmZip> => new AdmZip(await doc.toBuffer());
/** For each section, the bookmark that the footer in use counts to. */
async function countsTo(doc: Document): Promise<string[]> {
  const zip = await zipOf(doc);
  const read = (name: string): string => zip.getEntry(name)!.getData().toString('utf8');
  const rels = new Map([...read('word/_rels/document.xml.rels').matchAll(/<Relationship [^>]*>/g)].map((m) => [/Id="([^"]+)"/.exec(m[0])![1], /Target="([^"]+)"/.exec(m[0])![1]]));
  let inUse = '';
  return [...read('word/document.xml').matchAll(/<w:sectPr[ >].*?<\/w:sectPr>/g)].map((s) => {
    const ref = /<w:footerReference [^>]*>/.exec(s[0])?.[0];
    if (ref) inUse = rels.get(/r:id="([^"]+)"/.exec(ref)![1])!;
    return inUse ? /PAGEREF (\S+)/.exec(read(`word/${inUse}`))?.[1] ?? '' : '';
  });
}
/** The paragraphs of the body, with the bookmarks that sit in each. */
const marks = async (doc: Document): Promise<string[]> => [...(await zipOf(doc)).getEntry('word/document.xml')!.getData().toString('utf8').matchAll(/<w:p[ >].*?<\/w:p>/g)]
  .map((p) => [...p[0].matchAll(/w:name="(_AstraEnd[^"]*)"/g)].map((m) => m[1]).join(',') + (p[0].includes('<w:sectPr') ? '|end' : ''));
const made = async (operations: object[]): Promise<Document> => {
  const doc = await Document.create();
  await doc.batch(operations as never);
  return doc;
};

describe('page numbering per section', () => {
  it('starts again at the number asked for', async () => {
    const xml = (await zipOf(await made([...two, restart]))).getEntry('word/document.xml')!.getData().toString('utf8');
    const sections = [...xml.matchAll(/<w:sectPr[ >].*?<\/w:sectPr>/g)].map((s) => /<w:pgNumType w:start="(\d+)"/.exec(s[0])?.[1] ?? '');
    expect(sections).toEqual(['', '1']);
  });

  it('counts the pages of each numbering with its own bookmark', async () => {
    const doc = await made([...two, restart, footer(1, '{page} of {pages}', { numberFormat: 'lowerRoman' }), footer(2, 'Page {page} of {pages}')]);
    expect(await countsTo(doc)).toEqual(['_AstraEnd_1', '_AstraEnd']);
    const found = await marks(doc);
    expect(found.find((m) => m.endsWith('|end'))).toBe('_AstraEnd_1|end');
    expect(found[found.length - 1]).toBe('_AstraEnd');
    expect((await doc.validate()).valid).toBe(true);
  });

  it('keeps the section-end paragraph one that LibreOffice does not drop, and adds its space once', async () => {
    const doc = await made([...two, restart, footer(1, '{page}/{pages}')]);
    const again = await Document.open(await doc.toBuffer());
    for (const one of [doc, again]) {
      const xml = (await zipOf(one)).getEntry('word/document.xml')!.getData().toString('utf8');
      const last = /<w:p(?: [^>]*)?><w:pPr><w:sectPr.*?<\/w:p>/.exec(xml)![0];
      expect(last.match(/<w:t xml:space="preserve"> <\/w:t>/g)).toHaveLength(1);
    }
  });

  it('gives a section that inherits the footer its own count, whichever came first', async () => {
    for (const order of [[footer(1, '{page}/{pages}'), restart], [restart, footer(1, '{page}/{pages}')]]) {
      const doc = await made([...two, ...order]);
      expect(await countsTo(doc)).toEqual(['_AstraEnd_1', '_AstraEnd']);
    }
  });

  it('keeps the count right when content is added, and when the restart is taken away', async () => {
    const doc = await made([...two, restart, footer(1, '{page}/{pages}')]);
    const before = await marks(doc);
    await doc.batch([{ action: 'insert', type: 'paragraph', anchor: 'front', position: 'after', text: 'more' }] as never);
    expect((await marks(doc)).filter((m) => m === '_AstraEnd_1|end')).toHaveLength(1);
    expect(before.filter((m) => m === '_AstraEnd_1|end')).toHaveLength(1);
    await doc.batch([{ action: 'pageSetup', sectionIndex: 2, pageNumberStart: 'continue' }] as never);
    expect(await countsTo(doc)).toEqual(['_AstraEnd', '_AstraEnd']);
  });

  it('refuses a start number without a section when there are several', async () => {
    await expect(withAdvice(made([...two, { action: 'pageSetup', pageNumberStart: 1 }]))).rejects.toThrow(/E_VALIDATION.*sectionIndex/s);
  });

  it('is the same through every layer', async () => {
    const out = await inEveryLayer([...two, restart, footer(1, '{page} of {pages}')]);
    expect(out.cli).toContain('w:pgNumType w:start="1"');
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
  });
});
