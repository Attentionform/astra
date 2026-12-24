/** Placeholders in footnotes, endnotes and tables inside tables have an address, so they are filled like the others (C6). */
import { describe, it, expect, vi } from 'vitest';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { run } from '../../packages/cli/src/cli';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { inEveryLayer } from '../helpers/layers';
import { withAdvice } from '../helpers/advice';

type Listed = { count: number; places: Array<{ name: string; target?: string; kind: string }> };
const setup: object[] = [
  { action: 'insert', type: 'table', anchor: 'end', rows: [['outer', 'x']], id: 'tbl' },
  { action: 'insert', type: 'table', anchor: 'tbl:r1c2', rows: [['[Inner name]']] },
  { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Body', id: 'body' },
  { action: 'footnote', anchor: 'body', text: 'Source: [Source name]' },
  { action: 'endnote', anchor: 'body', text: 'See [Appendix]' },
];
const listed = async (doc: Document): Promise<Listed> => (await doc.read({ include: ['placeholders'] })).placeholders as unknown as Listed;
const part = async (doc: Document, name: string): Promise<string> => new AdmZip(await doc.toBuffer()).getEntry(name)!.getData().toString('utf8');

/** The document with its three placeholders marked, by the ids search gives. */
async function marked(): Promise<Document> {
  const doc = await Document.create();
  await doc.batch(setup as never);
  for (const words of ['[Inner name]', '[Source name]', '[Appendix]']) {
    const hit = (await doc.search(words)).matches[0] as { paragraphId?: string };
    await doc.batch([{ action: 'style', target: hit.paragraphId!, match: words, placeholder: true }] as never);
  }
  return doc;
}

describe('placeholders that had no address', () => {
  it('lists each with an address', async () => {
    const found = await listed(await marked());
    expect(found.count).toBe(3);
    expect(found.places.map((p) => p.kind).sort()).toEqual(['cell', 'endnote', 'footnote']);
    for (const place of found.places) expect(place.target).toMatch(/^[0-9A-F]{8}$/);
  });

  it('fills all three, after the file is opened again too', async () => {
    const doc = await Document.open(await (await marked()).toBuffer());
    await doc.batch([{ action: 'fill', values: { 'inner name': 'Ada', 'source name': 'Census', appendix: 'B' } }] as never);
    expect(await part(doc, 'word/document.xml')).toContain('>Ada<');
    expect(await part(doc, 'word/footnotes.xml')).toContain('Census');
    expect(await part(doc, 'word/footnotes.xml')).toContain('w:footnoteRef');
    expect(await part(doc, 'word/endnotes.xml')).toContain('>B<');
    expect('placeholders' in (await doc.read())).toBe(false);
    expect((await doc.validate()).valid).toBe(true);
  });

  it('records the change when tracked', async () => {
    const doc = await marked();
    await doc.batch([{ action: 'fill', values: { 'source name': 'Census' }, trackChanges: true }] as never);
    expect(await part(doc, 'word/footnotes.xml')).toContain('<w:ins ');
  });

  it('refuses what a note paragraph cannot take', async () => {
    const doc = await marked();
    const target = (await listed(doc)).places.find((p) => p.kind === 'footnote')!.target!;
    await expect(withAdvice(doc.batch([{ action: 'delete', target }] as never))).rejects.toThrow(/footnote.*replace/s);
  });

  it('is the same through every layer', async () => {
    const out = await inEveryLayer([...setup.slice(0, 3), { action: 'style', target: 'body', match: 'Body', placeholder: true }, { action: 'fill', values: { body: 'Done' } }]);
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
  });
});

it('search and replace in the CLI reach a footnote by the id that search prints', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'astra-note-'));
  const file = join(dir, 'a.docx');
  const doc = await Document.create();
  await doc.batch(setup as never);
  writeFileSync(file, await doc.toBuffer());
  const said: string[] = [];
  const keep = (...a: unknown[]): boolean => { said.push(a.map(String).join(' ')); return true; };
  const spies = [vi.spyOn(console, 'log').mockImplementation(keep), vi.spyOn(console, 'error').mockImplementation(keep),
    vi.spyOn(process.stdout, 'write').mockImplementation(keep as never), vi.spyOn(process.stderr, 'write').mockImplementation(keep as never)];
  try {
    expect(await run(['search', file, 'Source'])).toBe(0);
    expect(said.join('\n')).toMatch(/\[paragraph: [0-9A-F]{8}\]/);
    expect(await run(['replace', file, 'Source:', 'From:'])).toBe(0);
    expect([...new AdmZip(file).readAsText('word/footnotes.xml').matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((m) => m[1]).join('')).toContain('From:');
  } finally {
    for (const spy of spies) spy.mockRestore();
    rmSync(dir, { recursive: true, force: true });
  }
});
