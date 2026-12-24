/** `--style-guide default` is what a document gets with no guide, as its description says: the same parts, byte for byte. */
import { describe, it, expect, vi, afterAll } from 'vitest';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import AdmZip from 'adm-zip';
import { run } from '../../packages/cli/src/cli';
import { useReproducibleOutput } from '../helpers/reproducible';

useReproducibleOutput();

const markdown = '# Title\n\n> [!WARNING]\n> careful\n\n> [!TIP]\n> a tip\n\n| a | b |\n|---|---|\n| 1 | 2 |\n\n```\ncode\n```\n';
const dir = mkdtempSync(join(tmpdir(), 'astra-guide-'));
afterAll(() => rmSync(dir, { recursive: true, force: true }));
writeFileSync(join(dir, 'in.md'), markdown);

let n = 0;
const parts = async (guide: string | undefined, template: string) => {
  const file = join(dir, `${n++}.docx`);
  vi.spyOn(console, 'log').mockImplementation(() => undefined);
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  expect(await run(['create', file, '--template', template, '--from-md', join(dir, 'in.md'), ...(guide ? ['--style-guide', guide] : [])])).toBe(0);
  vi.restoreAllMocks();
  const zip = new AdmZip(file);
  return Object.fromEntries(['word/document.xml', 'word/styles.xml'].map((name) => [name, zip.readAsText(name)]));
};

describe('the guide named default', () => {
  for (const template of ['blank', 'report']) {
    it(`changes nothing on the ${template} template`, async () => {
      expect(await parts('default', template)).toEqual(await parts(undefined, template));
    });
  }
});
