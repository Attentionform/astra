/** `inspect` lists the header and footer paragraphs with their ids, so that they can be styled and edited (C19). */
import { describe, it, expect, vi } from 'vitest';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { run } from '../../packages/cli/src/cli';

const make = async (): Promise<Document> => {
  const doc = await Document.create();
  await doc.batch([
    { action: 'headerFooter', operation: 'set', targetType: 'header', text: 'ACME\tDraft' },
    { action: 'headerFooter', operation: 'set', targetType: 'footer', pageType: 'first', text: 'Cover footer' },
  ] as never);
  return doc;
};

type Entry = { part: string; pageType: string; sections: number[]; paragraphs: Array<{ id: string; style?: string; text: string }> };
const listed = async (doc: Document): Promise<Entry[]> => (await doc.read()).headersAndFooters as Entry[];

describe('inspect shows headers and footers', () => {
  it('gives each paragraph its id, style and text, with the kind and the sections', async () => {
    const parts = await listed(await make());
    expect(parts.map((p) => [p.part, p.pageType, p.sections, p.paragraphs.map((x) => [x.style, x.text])])).toEqual([
      ['header', 'default', [1], [['HeaderRule', 'ACME\tDraft']]],
      ['footer', 'first', [1], [['Footer', 'Cover footer']]],
    ]);
    expect(parts[0].paragraphs[0].id).toMatch(/^[0-9A-F]{8}$/);
  });

  it('says nothing for a document without headers and footers, and keeps the list in a window', async () => {
    expect('headersAndFooters' in (await (await Document.create()).read())).toBe(false);
    expect((await (await make()).read({ offset: 0, limit: 1 })).headersAndFooters).toHaveLength(2);
  });

  it('gives ids that style and replace take, after the file is saved and opened again', async () => {
    const id = (await listed(await make()))[0].paragraphs[0].id;
    const doc = await Document.open(await (await make()).toBuffer());
    await doc.batch([
      { action: 'style', target: id, match: 'ACME', color: '2A5DB0' },
      { action: 'style', target: id, borderBottom: { style: 'single', sz: 8, color: '2A5DB0' } },
    ] as never);
    const xml = new AdmZip(await doc.toBuffer()).getEntry('word/header1.xml')!.getData().toString('utf8');
    expect(xml).toContain('<w:color w:val="2A5DB0"/>');
    expect(xml).toContain('<w:pBdr><w:bottom ');
  });

  it('prints them in the CLI, as text and as JSON', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'astra-hf-'));
    const file = join(dir, 'a.docx');
    writeFileSync(file, await (await make()).toBuffer());
    const said: string[] = [];
    const keep = (...a: unknown[]): boolean => { said.push(a.map(String).join(' ')); return true; };
    const spies = [vi.spyOn(console, 'log').mockImplementation(keep), vi.spyOn(console, 'error').mockImplementation(keep),
      vi.spyOn(process.stdout, 'write').mockImplementation(keep as never), vi.spyOn(process.stderr, 'write').mockImplementation(keep as never)];
    try {
      expect(await run(['inspect', file])).toBe(0);
      expect(said.join('\n')).toMatch(/header default, section 1: [0-9A-F]{8} \[HeaderRule\] "ACME\\tDraft"/);
      expect(said.join('\n')).toMatch(/footer first, section 1: [0-9A-F]{8} \[Footer\] "Cover footer"/);
      said.length = 0;
      expect(await run(['inspect', file, '--json'])).toBe(0);
      expect(JSON.parse(said.join('')).headersAndFooters).toHaveLength(2);
    } finally {
      for (const spy of spies) spy.mockRestore();
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
