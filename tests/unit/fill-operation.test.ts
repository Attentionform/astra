/** `fill`: the placeholders of a document take their values in one operation, in every layer (C6, D9). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { inEveryLayer } from '../helpers/layers';
import { told } from '../helpers/advice';

const make = [
  { action: 'insert', type: 'paragraph', anchor: 'end', text: '[Client] meets [Client] on [Date: the day].', id: 'p' },
  { action: 'namedStyle', operation: 'apply', styleName: 'Placeholder', target: 'p', match: '[Client]', matchAll: true },
  { action: 'namedStyle', operation: 'apply', styleName: 'Placeholder', target: 'p', match: '[Date: the day]' },
];
const text = async (doc: Document, part = 'word/document.xml'): Promise<string> =>
  [...new AdmZip(await doc.toBuffer()).getEntry(part)!.getData().toString('utf8').matchAll(/<w:(?:t|delText|instrText)(?: [^>]*)?>([^<]*)</g)].map((m) => m[1]).join('');
const ready = async (): Promise<Document> => {
  const doc = await Document.create();
  await doc.batch(make as never);
  return doc;
};
const refused = async (doc: Document, operation: object): Promise<string> =>
  doc.batch([operation] as never).then(() => '', (e: Error) => told(e));

describe('fill', () => {
  it('fills by label or first words, every place only with all', async () => {
    const doc = await ready();
    const result = await doc.batch([{ action: 'fill', values: { client: 'Acme', date: '1 May' }, all: true }] as never);
    expect(result.warnings).toEqual([]);
    expect(await text(doc)).toContain('Acme meets Acme on 1 May.');
  });

  it('a place with a name of its own answers to that name before any place that only has the words: no all is needed, and the other place is left', async () => {
    const doc = await Document.create({ template: 'report' } as never);
    await doc.batch([
      { action: 'insert', type: 'paragraph', anchor: 'end', text: '[Date]', id: 'loose' },
      { action: 'namedStyle', operation: 'apply', styleName: 'Placeholder', target: 'loose' },
    ] as never);
    const result = await doc.batch([{ action: 'fill', values: { date: '12 December 2026' } }] as never);
    expect(result.success).toBe(true);
    const all = await text(doc);
    // The cover's date is filled and the paragraph that only says [Date] stays a place to fill.
    expect(all).toContain('12 December 2026');
    expect(all).toContain('[Date]');
    expect(all.match(/12 December 2026/g)).toHaveLength(1);
  });

  it('refuses a name in several places, an unknown name and two names for one place, and changes nothing', async () => {
    const doc = await ready();
    expect(await refused(doc, { action: 'fill', values: { client: 'Acme' } })).toMatch(/E_VALIDATION.*"client" stands for 2 places.*all:true/);
    expect(await refused(doc, { action: 'fill', values: { date: '1 May', nobody: 'x' } })).toMatch(/E_VALIDATION.*no placeholder is called "nobody".*client, date/);
    expect(await refused(doc, { action: 'fill', values: { date: '1 May', 'date: the day': '2 May' } })).toMatch(/E_VALIDATION.*name the same placeholder/);
    expect(await text(doc)).toContain('[Client] meets [Client] on [Date: the day].');
  });

  it('says a document without placeholders has none, not none left', async () => {
    const doc = await Document.create({ markdown: 'Plain words.\n' });
    expect(await refused(doc, { action: 'fill', values: { client: 'Acme' } })).toMatch(/the document has no placeholders\./);
  });

  it('reaches headers, and records a tracked change when asked', async () => {
    const doc = await Document.create({ template: 'report' });
    const result = await doc.batch([{ action: 'fill', values: { title: 'Orbit' }, all: true, trackChanges: true }] as never);
    expect(result.revisionIds?.length).toBeGreaterThan(0);
    expect(await text(doc)).toContain('Orbit');
  });

  it('fills a placeholder that is in a header', async () => {
    const doc = await Document.create();
    await doc.batch([{ action: 'headerFooter', operation: 'set', targetType: 'header', text: '[Project]' }] as never);
    const id = ((await doc.read()).headersAndFooters as Array<{ paragraphs: Array<{ id: string }> }>)[0].paragraphs[0].id;
    await doc.batch([{ action: 'namedStyle', operation: 'apply', styleName: 'Placeholder', target: id, match: '[Project]' }, { action: 'fill', values: { project: 'Orbit' } }] as never);
    expect(await text(doc, 'word/header1.xml')).toBe('Orbit');
  });

  it('records a style and a cleared format on a header paragraph when changes are tracked', async () => {
    const doc = await Document.create();
    await doc.batch([{ action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Project' }] as never);
    const id = ((await doc.read()).headersAndFooters as Array<{ paragraphs: Array<{ id: string }> }>)[0].paragraphs[0].id;
    const styled = await doc.batch([{ action: 'namedStyle', operation: 'apply', styleName: 'Placeholder', target: id, match: 'Project', trackChanges: true }] as never);
    const cleared = await doc.batch([{ action: 'clearFormat', target: id, trackChanges: true }] as never);
    expect(styled.revisionIds?.length).toBeGreaterThan(0);
    expect(cleared.revisionIds?.length).toBeGreaterThan(0);
  });

  it('is the same through every layer', async () => {
    const out = await inEveryLayer([...make, { action: 'fill', values: { client: 'Acme', date: '1 May' }, all: true }]);
    expect(out.cli).toContain('Acme');
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
  });
});
