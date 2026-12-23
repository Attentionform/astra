import { describe, expect, it, vi } from 'vitest';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { run } from '../../packages/cli/src/cli';
import { inEveryLayer } from '../helpers/layers';
import { withAdvice } from '../helpers/advice';

/** A green square, so that a replaced picture differs from the sample in bytes and in shape. */
const SQUARE = 'iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGMQyXGGIwYIBUeyzhEQDgA4kQZx4mWoYQAAAABJRU5ErkJggg==';

async function astra(args: string[]): Promise<{ code: number; stdout: string; stderr: string }> {
  const out: string[] = [];
  const err: string[] = [];
  const spies = [
    vi.spyOn(console, 'log').mockImplementation((...a: unknown[]) => { out.push(a.join(' ')); }),
    vi.spyOn(console, 'error').mockImplementation((...a: unknown[]) => { err.push(a.join(' ')); }),
    vi.spyOn(process.stdout, 'write').mockImplementation((c: unknown) => { out.push(String(c)); return true; }),
    vi.spyOn(process.stderr, 'write').mockImplementation((c: unknown) => { err.push(String(c)); return true; }),
  ];
  try {
    return { code: await run(args), stdout: out.join('\n'), stderr: err.join('\n') };
  } finally {
    spies.forEach((spy) => spy.mockRestore());
  }
}

const xmlOf = async (doc: Document, part = 'word/document.xml'): Promise<string> => new AdmZip(await doc.toBuffer()).readAsText(part);
const headerXml = async (doc: Document): Promise<string> => {
  const zip = new AdmZip(await doc.toBuffer());
  return zip.getEntries().filter((e) => /^word\/header\d*\.xml$/.test(e.entryName)).map((e) => zip.readAsText(e)).join('');
};
const extents = (xml: string): number[][] => [...xml.matchAll(/<wp:extent cx="(\d+)" cy="(\d+)"/g)].map((m) => [Number(m[1]), Number(m[2])]);

async function withLogos(): Promise<Document> {
  const doc = await Document.create();
  await doc.batch([
    { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Cover' },
    { action: 'image', operation: 'insert', anchor: 'end', sample: 'logo' },
    { action: 'image', operation: 'insert', target: 'header', sample: 'logo', placeholder: { name: 'logo' } },
  ]);
  return doc;
}

const places = async (doc: Document): Promise<any[]> => ((await doc.read({ include: ['placeholders'] })) as any).placeholders?.places ?? [];

describe('a logo place', () => {
  it('holds a sample picture and a mark of its own for every place', async () => {
    const doc = await withLogos();
    expect(await xmlOf(doc)).toContain('w:name="astra_slot_logo"');
    expect(await headerXml(doc)).toContain('w:name="astra_slot_logo__2"');
    const listed = await places(doc);
    expect(listed.map((p) => [p.slot, p.kind, p.mark, p.sample])).toEqual([
      ['logo', 'picture', 'astra_slot_logo', true],
      ['logo', 'picture', 'astra_slot_logo__2', true],
    ]);
    expect(listed.every((p) => typeof p.target === 'string')).toBe(true);
    expect(((await doc.read({})) as any).placeholders).toEqual({ count: 2, names: [{ name: 'logo', places: 2 }] });
  });

  it('fill puts one picture in every place, inside the size of the place, and can do it again', async () => {
    const doc = await withLogos();
    await doc.batch([{ action: 'fill', values: { logo: { fileData: SQUARE } } }]);
    const [body] = extents(await xmlOf(doc));
    expect(body).toEqual([548640, 548640]);
    expect(extents(await headerXml(doc))[0]).toEqual([548640, 548640]);
    expect((await places(doc)).map((p) => p.sample)).toEqual([false, false]);
    expect(((await doc.read({})) as any).placeholders?.count ?? 0).toBe(0);
    // The sample again takes the whole place: the place did not shrink to the square.
    await doc.batch([{ action: 'fill', values: { logo: { sample: 'logo' } } }]);
    expect(extents(await xmlOf(doc))[0]).toEqual([1371600, 548640]);
    expect((await places(doc)).map((p) => p.sample)).toEqual([true, true]);
  });

  it('name@target fills one place, and image replace does the same', async () => {
    const doc = await withLogos();
    const [cover, head] = await places(doc);
    await doc.batch([{ action: 'fill', values: { [`logo@${head.target}`]: { fileData: SQUARE } } }]);
    expect((await places(doc)).map((p) => p.sample)).toEqual([true, false]);
    await doc.batch([{ action: 'image', operation: 'replace', target: cover.target, fileData: SQUARE, altText: 'Acme' }]);
    expect((await places(doc)).map((p) => p.sample)).toEqual([false, false]);
    expect(await xmlOf(doc)).toContain('descr="Acme"');
  });

  it('refuses a text for a picture place and a picture for a text place, and changes nothing', async () => {
    const doc = await withLogos();
    await doc.batch([{ action: 'insert', type: 'paragraph', anchor: 'end', text: 'Client', placeholder: { name: 'client' } }]);
    const before = await xmlOf(doc);
    await expect(withAdvice(doc.batch([{ action: 'fill', values: { logo: 'Acme' } }]))).rejects.toThrow(/picture place.*filePath/s);
    await expect(doc.batch([{ action: 'fill', values: { client: { fileData: SQUARE } } }])).rejects.toThrow(/takes a text/);
    expect(await xmlOf(doc)).toBe(before);
  });

  it('a batch that fails later leaves the header and its picture as they were', async () => {
    const doc = await withLogos();
    const before = await headerXml(doc);
    await expect(doc.batch([{ action: 'fill', values: { logo: { fileData: SQUARE } } }, { action: 'fill', values: { nothing: 'x' } }])).rejects.toThrow(/nothing/);
    expect(await headerXml(doc)).toBe(before);
    expect((await places(doc)).map((p) => p.sample)).toEqual([true, true]);
  });

  it('keeps one name for one kind, and takes exactly one picture source', async () => {
    const doc = await withLogos();
    await expect(doc.batch([{ action: 'insert', type: 'paragraph', anchor: 'end', text: 'Logo', placeholder: { name: 'logo' } }])).rejects.toThrow(/already in this document/);
    await expect(doc.batch([{ action: 'image', operation: 'insert', anchor: 'end', sample: 'logo', fileData: SQUARE }])).rejects.toThrow(/sample/);
    await doc.batch([{ action: 'insert', type: 'paragraph', anchor: 'end', text: 'Sign', placeholder: { name: 'sign' } }]);
    await expect(doc.batch([{ action: 'image', operation: 'insert', anchor: 'end', fileData: SQUARE, placeholder: { name: 'sign' } }])).rejects.toThrow(/already in this document/);
  });

  it('a tracked replace keeps the old picture as deleted', async () => {
    const doc = await withLogos();
    await doc.batch([{ action: 'fill', values: { logo: { fileData: SQUARE } }, trackChanges: true }]);
    const xml = await xmlOf(doc);
    expect(xml).toMatch(/<w:del [^>]*>.*<w:drawing>/s);
    expect(xml).toMatch(/<w:ins [^>]*>.*<w:drawing>/s);
    expect((await places(doc)).map((p) => p.sample)).toEqual([false, false]);
  });
});

describe('a logo place in every layer', () => {
  it('the same operations give the same document', async () => {
    const out = await inEveryLayer([
      { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Cover' },
      { action: 'insert', type: 'image', anchor: 'end', sample: 'logo' },
      { action: 'image', operation: 'insert', anchor: 'end', sample: 'logo' },
      { action: 'fill', values: { logo: { fileData: SQUARE } } },
    ]);
    expect(out.cli).toContain('w:name="astra_slot_logo__2"');
    expect(extents(out.cli)).toEqual([[548640, 548640], [548640, 548640]]);
    expect(out.mcp).toEqual(out.cli);
    expect(out.toolkit).toEqual(out.cli);
    expect(out.document).toEqual(out.cli);
  });

  it('astra fill --set-image puts a file from anywhere into the place, and lists what takes one', async () => {
    const folder = mkdtempSync(join(tmpdir(), 'astra-logo-'));
    const elsewhere = mkdtempSync(join(tmpdir(), 'astra-logo-art-'));
    const file = join(folder, 'letter.docx');
    writeFileSync(file, await (await withLogos()).toBuffer());
    const art = join(elsewhere, 'art.png');
    writeFileSync(art, Buffer.from(SQUARE, 'base64'));
    const listed = await astra(['fill', file]);
    expect(listed.stdout).toContain('--set-image logo=<file>  sample picture (2 places');
    const wrong = await astra(['fill', file, '--set', 'logo=Acme']);
    expect(wrong.code).toBe(1);
    expect(wrong.stderr).toContain('--set-image name=<file>');
    const missing = await astra(['fill', file, '--set-image', `logo=${join(elsewhere, 'no.png')}`]);
    expect(missing.code).toBe(1);
    expect(missing.stderr).toContain('cannot read the picture');
    const done = await astra(['fill', file, '--set-image', `logo=${art}`, '--json']);
    expect(done.code).toBe(0);
    expect((await astra(['fill', file])).stdout).toContain('a picture, to replace');
    rmSync(folder, { recursive: true, force: true });
    rmSync(elsewhere, { recursive: true, force: true });
  });
});

describe('a picture in a table cell', () => {
  async function withCellLogo(op: Record<string, unknown>): Promise<Document> {
    const doc = await Document.create();
    await doc.batch([{ action: 'insert', type: 'table', anchor: 'end', id: 'band', rows: [['', 'b'], ['c', 'd']] }]);
    await doc.batch([{ anchor: 'table:1:r1c1', sample: 'logo', ...op } as never]);
    return doc;
  }

  for (const [label, op] of [['image insert', { action: 'image', operation: 'insert' }], ['insert type image', { action: 'insert', type: 'image' }]] as const) {
    it(`${label} takes a cell address, and the place is filled and replaced there`, async () => {
      const doc = await withCellLogo(op);
      const xml = await xmlOf(doc);
      const cell = /<w:tc>.*?<\/w:tc>/s.exec(xml)![0];
      expect(cell).toContain('w:name="astra_slot_logo"');
      // The picture takes the place of the empty paragraph of the cell.
      expect(cell.match(/<w:p[ >]/g)).toHaveLength(1);
      const [place] = await places(doc);
      expect([place.kind, place.target]).toEqual(['picture', expect.stringMatching(/:r1c1$/)]);
      await doc.batch([{ action: 'fill', values: { [`logo@${place.target}`]: { fileData: SQUARE } } }]);
      expect((await places(doc))[0].sample).toBe(false);
      await doc.batch([{ action: 'image', operation: 'replace', target: place.target, sample: 'logo' }]);
      expect((await places(doc))[0].sample).toBe(true);
    });
  }

  it('keeps the words of a cell that has them', async () => {
    const doc = await withCellLogo({ action: 'image', operation: 'insert', anchor: 'table:1:r2c1' });
    const cells = (await xmlOf(doc)).match(/<w:tc>.*?<\/w:tc>/gs)!;
    expect(cells[2]).toContain('>c<');
    expect(cells[2]).toContain('<w:drawing>');
  });
});
