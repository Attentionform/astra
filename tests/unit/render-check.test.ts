/** The page comparison of the render check (P2): what counts as the same page. */
import { describe, it, expect } from 'vitest';
import { deflateSync } from 'zlib';
// @ts-expect-error a plain script helper without types
import { comparePages } from '../../scripts/lib/png-ink.mjs';

/** An 8-bit gray PNG; `pixel` gives each value. The reader does not check the chunk checksums. */
function png(width: number, height: number, pixel: (x: number, y: number) => number): Buffer {
  const chunk = (type: string, data: Buffer): Buffer => {
    const head = Buffer.alloc(8);
    head.writeUInt32BE(data.length, 0);
    head.write(type, 4, 'latin1');
    return Buffer.concat([head, data, Buffer.alloc(4)]);
  };
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8;
  const raw = Buffer.alloc((width + 1) * height);
  for (let y = 0; y < height; y++) for (let x = 0; x < width; x++) raw[y * (width + 1) + 1 + x] = pixel(x, y);
  return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk('IHDR', ihdr), chunk('IDAT', deflateSync(raw)), chunk('IEND', Buffer.alloc(0))]);
}

const white = png(100, 100, () => 255);

describe('comparing a rendered page with the stored one', () => {
  it('takes the same page and faint noise as the same', () => {
    expect(comparePages(white, white).same).toBe(true);
    expect(comparePages(white, png(100, 100, (x) => (x % 2 === 0 ? 240 : 255))).same).toBe(true);
  });

  it('sees a block of ink that appeared, moved or went', () => {
    const block = (at: number) => png(100, 100, (x, y) => (x >= at && x < at + 10 && y >= 10 && y < 20 ? 0 : 255));
    expect(comparePages(white, block(10))).toMatchObject({ same: false });
    expect(comparePages(block(10), block(50))).toMatchObject({ same: false });
    expect(comparePages(block(10), block(10)).same).toBe(true);
  });

  it('sees a page of another size', () => {
    expect(comparePages(white, png(100, 120, () => 255))).toMatchObject({ same: false, reason: expect.stringContaining('size') });
  });
});
