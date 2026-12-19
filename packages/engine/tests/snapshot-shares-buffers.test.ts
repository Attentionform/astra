/** The snapshot before an edit reads a picture once, however many edits follow, and a failed batch still restores the package. */
import AdmZip from 'adm-zip';
import { describe, expect, it } from 'vitest';
import { Document } from '../src/index';
import type { DocxParser } from '../src/parser';

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhWpI6QAAAABJRU5ErkJggg==';
type Doc = Awaited<ReturnType<typeof Document.create>>;
const parserOf = (doc: Doc) => (doc as unknown as { parser: DocxParser }).parser;
const media = (snapshot: Map<string, Buffer>) => [...snapshot].find(([name]) => name.startsWith('word/media/'))!;
async function withPicture(): Promise<Doc> {
  const doc = await Document.create({ markdown: 'one\n' });
  await doc.batch([{ action: 'image', operation: 'insert', anchor: 'end', fileData: PNG }] as never);
  return Document.open(await doc.toBuffer());
}

describe('the package snapshot', () => {
  it('shares the bytes of a part that did not change', async () => {
    const parser = parserOf(await withPicture());
    expect(media(parser.capturePackageSnapshot())[1]).toBe(media(parser.capturePackageSnapshot())[1]);
  });

  it('reads a part again after it was written', async () => {
    const parser = parserOf(await withPicture());
    const [name, first] = media(parser.capturePackageSnapshot());
    const other = Buffer.concat([first, Buffer.from([0])]);
    parser.getZipAdapter().writeBuffer!(name, other);
    expect(media(parser.capturePackageSnapshot())[1].equals(other)).toBe(true);
  });

  it('brings a picture back after a failed batch that removed it', async () => {
    const doc = await withPicture();
    const before = new AdmZip(await doc.toBuffer()).getEntries().filter((e) => e.entryName.startsWith('word/media/')).map((e) => e.getData());
    const picture = doc.ast.sections[0]!.nodes.find((n) => n.type === 'image')!.id;
    await doc.batch([{ action: 'delete', target: picture }, { action: 'replace', target: 'no-such-id', text: 'x' }] as never).catch(() => undefined);
    const after = new AdmZip(await doc.toBuffer()).getEntries().filter((e) => e.entryName.startsWith('word/media/')).map((e) => e.getData());
    expect(after).toEqual(before);
  });
});
