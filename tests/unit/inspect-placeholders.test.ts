/** `inspect` says which placeholders are left, by the names `fill` takes, and lists every place when asked (C6). */
import { describe, it, expect, vi } from 'vitest';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Document } from '../../packages/engine/src/index';
import { run } from '../../packages/cli/src/cli';

type Summary = { count: number; names: Array<{ name: string; places: number }>; places?: Array<{ name: string; text: string; target?: string }> };
const report = (): Promise<Document> => Document.create({ template: 'report' });

describe('inspect and placeholders', () => {
  it('summarizes them by the names fill takes', async () => {
    const found = (await (await report()).read()).placeholders as Summary;
    expect(found.names[0]).toEqual({ name: 'title', places: 1 });
    expect(found.count).toBeGreaterThanOrEqual(found.names.length);
    expect(found.places).toBeUndefined();
  });

  it('gives every place with include placeholders, and the names fill them', async () => {
    const doc = await report();
    const found = (await doc.read({ include: ['placeholders'] })).placeholders as Summary;
    expect(found.places).toHaveLength(found.count);
    expect(found.places![0]).toMatchObject({ name: 'title', text: '[Report title]' });
    // The logo is a picture place: it takes a picture, not words, and the names that stand for words are filled here.
    expect(found.places!.find((p) => p.name === 'logo')).toMatchObject({ kind: 'picture', sample: true });
    const words = found.names.filter((n) => n.name !== 'logo');
    await doc.batch([{ action: 'fill', values: Object.fromEntries(words.map((n) => [n.name, 'x'])), all: true }] as never);
    expect(((await doc.read()).placeholders as Summary).names).toEqual([{ name: 'logo', places: 1 }]);
  });

  it('prints them in the CLI', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'astra-ph-'));
    const file = join(dir, 'a.docx');
    writeFileSync(file, await (await report()).toBuffer());
    const said: string[] = [];
    const keep = (...a: unknown[]): boolean => { said.push(a.map(String).join(' ')); return true; };
    const spies = [vi.spyOn(console, 'log').mockImplementation(keep), vi.spyOn(console, 'error').mockImplementation(keep),
      vi.spyOn(process.stdout, 'write').mockImplementation(keep as never), vi.spyOn(process.stderr, 'write').mockImplementation(keep as never)];
    try {
      expect(await run(['inspect', file])).toBe(0);
      expect(said.join('\n')).toMatch(/placeholders: \d+ left: title, subtitle, client/);
      said.length = 0;
      expect(await run(['inspect', file, '--include', 'placeholders'])).toBe(0);
      expect(said.join('\n')).toMatch(/placeholder title at t_\d+:r2c1:p1: \[Report title\]/);
      said.length = 0;
      expect(await run(['inspect', file, '--json'])).toBe(0);
      expect(JSON.parse(said.join('')).placeholders.names.length).toBeGreaterThan(3);
    } finally {
      for (const spy of spies) spy.mockRestore();
      rmSync(dir, { recursive: true, force: true });
    }
  });
});

it('keeps the brackets of a label that only holds some, and takes that name', async () => {
  const doc = await Document.create();
  await doc.batch([{ action: 'insert', type: 'paragraph', anchor: 'end', text: 'Signed by [Signer]', placeholder: true }] as never);
  const found = (await doc.read()).placeholders as Summary;
  expect(found.names).toEqual([{ name: 'signed by [signer]', places: 1 }]);
  await doc.batch([{ action: 'fill', values: { [found.names[0].name]: 'Signed by Ada' } }] as never);
  expect('placeholders' in (await doc.read())).toBe(false);
});
