// A package with a huge number of entries costs memory for each before any of them is read, so their number has a limit of its own.
import { describe, expect, it, vi } from 'vitest';
import AdmZip from 'adm-zip';
import { checkZipBombCeilings, ZIP_BOMB_MAX_ENTRIES } from '../../packages/engine/src/zip-hardening';

const packed = (count: number): AdmZip => {
  const zip = new AdmZip();
  for (let i = 0; i < count; i++) zip.addFile(`p/${i}.xml`, Buffer.from('<a/>'));
  return new AdmZip(zip.toBuffer());
};

describe('the number of entries of a package', () => {
  it('is refused above the limit before the entries are read', () => {
    const zip = packed(ZIP_BOMB_MAX_ENTRIES + 1);
    const read = vi.spyOn(zip, 'getEntries');
    expect(() => checkZipBombCeilings(zip as never)).toThrow(/E_LIMIT.*entries/);
    expect(read).not.toHaveBeenCalled();
  });

  it('is accepted at the limit', () => {
    expect(checkZipBombCeilings(packed(ZIP_BOMB_MAX_ENTRIES) as never).entryCount).toBe(ZIP_BOMB_MAX_ENTRIES);
  });
});
