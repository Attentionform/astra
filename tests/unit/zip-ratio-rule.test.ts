import { describe, it, expect, afterEach } from 'vitest';
import { checkZipBombCeilings } from '../../packages/engine/src/zip-hardening';

/** One entry that unpacks to `size` bytes from `compressed`, as the central directory declares it. */
const zip = (entryName: string, size: number, compressed: number) => ({ getEntries: () => [{ entryName, header: { size, compressedSize: compressed } }] });
const MB = 1024 * 1024;

describe('zip ratio rule', () => {
  const env = process.env.ASTRA_MAX_RATIO;
  afterEach(() => {
    if (env === undefined) delete process.env.ASTRA_MAX_RATIO;
    else process.env.ASTRA_MAX_RATIO = env;
  });
  const opens = (name: string, size: number, compressed: number, opts = {}) => () => checkZipBombCeilings(zip(name, size, compressed), { sourceCompressedBytes: compressed, ...opts });

  it('takes a repetitive part and a flat picture of ordinary size', () => {
    expect(opens('word/document.xml', MB, 3400)).not.toThrow();
    expect(opens('word/media/image1.bmp', 720054, 741)).not.toThrow();
    expect(opens('word/media/image1.bmp', 150 * MB, 150000)).not.toThrow();
  });

  it('refuses a large XML part, an embedded package and other parts as before', () => {
    expect(opens('word/document.xml', 6 * MB, 6000)).toThrow(/E_LIMIT.*ratio/);
    expect(opens('word/embeddings/book.xlsx', 100000, 500)).toThrow(/E_LIMIT.*ratio/);
    expect(opens('word/media/shape.svg', 6 * MB, 6000)).toThrow(/E_LIMIT.*ratio/);
  });

  it('applies a ratio the caller gives to every part', () => {
    expect(opens('word/media/image1.bmp', 720054, 741, { maxRatio: 100 })).toThrow(/E_LIMIT.*ratio/);
    process.env.ASTRA_MAX_RATIO = '100';
    expect(opens('word/document.xml', MB, 3400)).toThrow(/E_LIMIT.*ratio/);
  });

  it('keeps the limit on the unpacked total', () => {
    expect(opens('word/media/image1.bmp', 300 * MB, 300000)).toThrow(/E_LIMIT.*total/);
  });
});
