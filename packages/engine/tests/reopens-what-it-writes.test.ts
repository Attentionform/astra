/** A file this library writes is one it opens again, however well its parts compress. */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { Document } from '../src/index';

/** A 24-bit BMP of one colour, as a screenshot of an empty window: it deflates about 1000 to 1. */
function flatBmp(width: number, height: number): Buffer {
  const out = Buffer.alloc(54 + Math.ceil((width * 3) / 4) * 4 * height, 0xff);
  out.fill(0, 0, 54);
  out.write('BM');
  out.writeUInt32LE(out.length, 2);
  out.writeUInt32LE(54, 10);
  out.writeUInt32LE(40, 14);
  out.writeInt32LE(width, 18);
  out.writeInt32LE(height, 22);
  out.writeUInt16LE(1, 26);
  out.writeUInt16LE(24, 28);
  return out;
}

describe('a file with a part that compresses very well', () => {
  it('opens again: a picture of one colour', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-flat-'));
    try {
      const picture = path.join(dir, 'screen.bmp');
      fs.writeFileSync(picture, flatBmp(600, 400));
      const doc = await Document.create({ markdown: 'one\n' });
      await doc.batch([{ action: 'image', operation: 'insert', anchor: 'end', filePath: picture }] as never, { allowedDir: dir });
      const again = await Document.open(await doc.toBuffer());
      expect(again.ast.sections[0].nodes.some((node) => node.type === 'image')).toBe(true);
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  });

  it('opens again: a body of one repeated letter, saved twice', async () => {
    const doc = await Document.create({ markdown: 'one\n' });
    await doc.batch([{ action: 'replace', target: doc.ast.sections[0].nodes[0].id, text: 'x'.repeat(400_000) }] as never);
    const again = await Document.open(await (await Document.open(await doc.toBuffer())).toBuffer());
    expect(again.ast.sections[0].nodes[0].metadata.text).toHaveLength(400_000);
  });
});
