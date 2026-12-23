/** A failed export or render must not leave a copy of the document in the temporary folder, unless the person asked to keep it. */
import { describe, it, expect, afterEach, vi } from 'vitest';
import { existsSync, writeFileSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { keepForForensics, secureMkdtemp } from '../../packages/engine/src/tmp';

const saved = { keep: process.env.ASTRA_KEEP_FAILED_TEMP, debug: process.env.ASTRA_DEBUG };
afterEach(() => {
  vi.restoreAllMocks();
  for (const [name, value] of [['ASTRA_KEEP_FAILED_TEMP', saved.keep], ['ASTRA_DEBUG', saved.debug]] as const) {
    if (value === undefined) delete process.env[name];
    else process.env[name] = value;
  }
});

function failedRun(): string {
  const dir = secureMkdtemp('astra-pdf-');
  writeFileSync(join(dir, 'doc.docx'), 'the document');
  vi.spyOn(process.stderr, 'write').mockImplementation(() => true);
  keepForForensics(dir, 'PDF export failed');
  return dir;
}

describe('the temporary copy of a failed export', () => {
  it('is deleted', () => {
    delete process.env.ASTRA_KEEP_FAILED_TEMP;
    delete process.env.ASTRA_DEBUG;
    expect(existsSync(failedRun())).toBe(false);
  });

  for (const name of ['ASTRA_KEEP_FAILED_TEMP', 'ASTRA_DEBUG']) {
    it(`is kept when ${name} asks for it`, () => {
      delete process.env.ASTRA_KEEP_FAILED_TEMP;
      delete process.env.ASTRA_DEBUG;
      process.env[name] = '1';
      const dir = failedRun();
      expect(existsSync(join(dir, 'doc.docx'))).toBe(true);
      rmSync(dir, { recursive: true, force: true });
    });
  }
});
