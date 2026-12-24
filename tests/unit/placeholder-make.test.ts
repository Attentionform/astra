/** `placeholder` on `style` and `insert`: a writer makes placeholders, with a name that `fill` takes (C6). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { inEveryLayer } from '../helpers/layers';
import { told } from '../helpers/advice';

const xml = async (doc: Document, part = 'word/document.xml'): Promise<string> => new AdmZip(await doc.toBuffer()).getEntry(part)!.getData().toString('utf8');
const text = (body: string): string => [...body.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((m) => m[1]).join('');
const paragraph = (id: string, words: string): object => ({ action: 'insert', type: 'paragraph', anchor: 'end', text: words, id });
const refused = async (operations: object[]): Promise<string> => (await Document.create()).batch(operations as never).then(() => '', (e: Error) => told(e));

describe('making placeholders', () => {
  it('marks the words of match and gives them a name that fill takes', async () => {
    const doc = await Document.create();
    await doc.batch([paragraph('p', 'Prepared for Acme Ltd today.'), { action: 'style', target: 'p', match: 'Acme Ltd', placeholder: { name: 'client' } }] as never);
    const before = await xml(doc);
    expect(before).toMatch(/<w:bookmarkStart w:id="\d+" w:name="astra_slot_client"\/><w:r><w:rPr><w:rStyle w:val="Placeholder"\/>/);
    await doc.batch([{ action: 'fill', values: { client: 'Orbit' } }] as never);
    expect(text(await xml(doc))).toContain('Prepared for Orbit today.');
    expect(await xml(doc)).not.toContain('w:val="Placeholder"');
  });

  it('marks an inserted paragraph, a whole paragraph and a header paragraph, without a name too', async () => {
    const doc = await Document.create();
    await doc.batch([
      { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Your summary here', placeholder: { name: 'summary' } },
      paragraph('q', 'Second line'),
      { action: 'style', target: 'q', placeholder: true },
      { action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Project name' },
    ] as never);
    const id = ((await doc.read()).headersAndFooters as Array<{ paragraphs: Array<{ id: string }> }>)[0].paragraphs[0].id;
    await doc.batch([{ action: 'style', target: id, placeholder: { name: 'project' } }] as never);
    await doc.batch([{ action: 'fill', values: { summary: 'Short.', 'second line': 'Done.', project: 'Orbit' } }] as never);
    expect(text(await xml(doc))).toContain('Short.Done.');
    expect(text(await xml(doc, 'word/header1.xml'))).toBe('Orbit');
  });

  it('refuses a name that Word would not keep, a second use of a name, and one name for two places', async () => {
    const two = [paragraph('p', 'one and one'), paragraph('q', 'two')];
    expect(await refused([...two, { action: 'style', target: 'p', match: 'and', placeholder: { name: 'my name' } }])).toMatch(/E_VALIDATION.*letters, digits and _/);
    expect(await refused([...two, { action: 'style', target: 'p', match: 'and', placeholder: { name: 'a__2' } }])).toMatch(/E_VALIDATION.*__/);
    expect(await refused([...two, { action: 'style', target: 'p', match: 'and', placeholder: { name: 'x' } }, { action: 'style', target: 'q', placeholder: { name: 'X' } }])).toMatch(/E_VALIDATION.*"X" is already/);
    expect(await refused([...two, { action: 'style', target: 'p', match: 'one', matchAll: true, placeholder: { name: 'x' } }])).toMatch(/E_VALIDATION.*one place/);
    expect(await refused([...two, { action: 'style', target: ['p', 'q'], placeholder: { name: 'x' } }])).toMatch(/E_VALIDATION.*one place/);
  });

  it('is the same through every layer', async () => {
    const out = await inEveryLayer([paragraph('p', 'Prepared for Acme.'), { action: 'style', target: 'p', match: 'Acme', placeholder: { name: 'client' } }]);
    expect(out.cli).toContain('astra_slot_client');
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
  });
});
