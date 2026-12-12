/**
 * Reads PNG page images (8-bit gray, gray+alpha, RGB or RGBA, not interlaced) with no dependencies:
 * `countInk` counts dark pixels (a render of a page with text has ink; a blank page has none) and
 * `comparePages` says whether two renders show the same page.
 */
import { inflateSync } from 'node:zlib';

const SIGNATURE = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

export function isPng(bytes) {
  return bytes.length >= 8 && bytes.subarray(0, 8).equals(SIGNATURE);
}

export function pngInfo(bytes) {
  if (!isPng(bytes)) throw new Error('not a PNG');
  return {
    width: bytes.readUInt32BE(16),
    height: bytes.readUInt32BE(20),
    bitDepth: bytes[24],
    colorType: bytes[25],
    interlace: bytes[28],
  };
}

/** The pixel rows of an 8-bit PNG that is not interlaced, with the filters undone. */
function decode(bytes) {
  const info = pngInfo(bytes);
  const channels = { 0: 1, 2: 3, 4: 2, 6: 4 }[info.colorType];
  if (!channels || info.bitDepth !== 8 || info.interlace !== 0) {
    throw new Error(`unsupported PNG (colorType ${info.colorType}, bitDepth ${info.bitDepth}, interlace ${info.interlace})`);
  }
  const idat = [];
  for (let at = 8; at + 8 <= bytes.length; ) {
    const length = bytes.readUInt32BE(at);
    const type = bytes.toString('latin1', at + 4, at + 8);
    if (type === 'IDAT') idat.push(bytes.subarray(at + 8, at + 8 + length));
    at += 12 + length;
  }
  const raw = inflateSync(Buffer.concat(idat));
  const stride = info.width * channels;
  const rows = [];
  let previous = Buffer.alloc(stride);
  for (let y = 0; y < info.height; y++) {
    const filter = raw[y * (stride + 1)];
    const line = Buffer.from(raw.subarray(y * (stride + 1) + 1, (y + 1) * (stride + 1)));
    for (let x = 0; x < stride; x++) {
      const left = x >= channels ? line[x - channels] : 0;
      const up = previous[x];
      const upLeft = x >= channels ? previous[x - channels] : 0;
      let add = 0;
      if (filter === 1) add = left;
      else if (filter === 2) add = up;
      else if (filter === 3) add = (left + up) >> 1;
      else if (filter === 4) {
        const p = left + up - upLeft;
        const pa = Math.abs(p - left);
        const pb = Math.abs(p - up);
        const pc = Math.abs(p - upLeft);
        add = pa <= pb && pa <= pc ? left : pb <= pc ? up : upLeft;
      } else if (filter !== 0) throw new Error(`bad PNG filter ${filter}`);
      line[x] = (line[x] + add) & 0xff;
    }
    rows.push(line);
    previous = line;
  }
  return { info, channels, rows };
}

export function countInk(bytes, darkBelow = 128) {
  const { info, channels, rows } = decode(bytes);
  let ink = 0;
  for (const line of rows) {
    for (let x = 0; x < info.width; x++) {
      const base = x * channels;
      const luminance =
        info.colorType === 0 || info.colorType === 4
          ? line[base]
          : (line[base] * 299 + line[base + 1] * 587 + line[base + 2] * 114) / 1000;
      if (luminance < darkBelow) ink++;
    }
  }
  return { ...info, ink };
}

const CELL = 4;

/** The red, green and blue of each 4 by 4 block, averaged, so that a one-pixel difference of anti-aliasing does not count. */
function blocks({ info, channels, rows }) {
  const gray = info.colorType === 0 || info.colorType === 4;
  const across = Math.ceil(info.width / CELL);
  const out = [];
  for (let top = 0; top < info.height; top += CELL) {
    const sums = Array.from({ length: across }, () => [0, 0, 0, 0]);
    for (let y = top; y < Math.min(top + CELL, info.height); y++) {
      for (let x = 0; x < info.width; x++) {
        const sum = sums[Math.floor(x / CELL)];
        for (let c = 0; c < 3; c++) sum[c] += rows[y][x * channels + (gray ? 0 : c)];
        sum[3]++;
      }
    }
    for (const [r, g, b, n] of sums) out.push([r / n, g / n, b / n]);
  }
  return out;
}

/**
 * Whether two page images show the same page. `changed` is the share of blocks whose colour differs by more than `step` (of 255); the pages
 * are the same when that share is at most `tolerance`.
 */
export function comparePages(expected, actual, { step = 24, tolerance = 0.001 } = {}) {
  const a = decode(expected);
  const b = decode(actual);
  if (a.info.width !== b.info.width || a.info.height !== b.info.height) {
    return { same: false, changed: 1, reason: `size ${a.info.width}x${a.info.height} became ${b.info.width}x${b.info.height}` };
  }
  const before = blocks(a);
  const after = blocks(b);
  const differ = before.filter((cell, i) => cell.some((value, c) => Math.abs(value - after[i][c]) > step)).length;
  const changed = differ / before.length;
  return changed <= tolerance ? { same: true, changed } : { same: false, changed, reason: `${(changed * 100).toFixed(2)}% of the page differs` };
}
