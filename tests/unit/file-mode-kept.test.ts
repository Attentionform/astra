/** A command that writes a file keeps who may read it. */
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { run } from '../../packages/cli/src/cli';

let dir: string;
const at = (name: string) => path.join(dir, name);

beforeAll(async () => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-mode-'));
  vi.spyOn(console, 'log').mockImplementation(() => {});
  vi.spyOn(console, 'error').mockImplementation(() => {});
  await run(['create', at('a.docx')]);
  await run(['append', at('a.docx'), 'alpha']);
  await run(['history', at('a.docx'), '--init']);
  fs.writeFileSync(at('ops.json'), JSON.stringify([{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'more' }]));
  fs.writeFileSync(at('b.md'), 'Composed.\n');
});

afterAll(() => {
  vi.restoreAllMocks();
  fs.rmSync(dir, { recursive: true, force: true });
});

describe.skipIf(process.platform === 'win32')('the mode of a private file', () => {
  it.each([
    ['replace', () => ['replace', at('a.docx'), 'alpha', 'alpha.', '--all']],
    ['append', () => ['append', at('a.docx'), 'beta']],
    ['batch', () => ['batch', at('a.docx'), at('ops.json')]],
    ['compose', () => ['compose', at('a.docx'), at('b.md')]],
    ['normalize', () => ['normalize', at('a.docx')]],
    ['revert', () => ['revert', at('a.docx')]],
    ['redo', () => ['redo', at('a.docx')]],
  ])('stays after %s', async (_name, args) => {
    for (const mode of [0o600, 0o660]) {
      fs.chmodSync(at('a.docx'), mode);
      if (_name === 'redo' && mode === 0o660) await run(['revert', at('a.docx')]);
      expect(await run(args())).toBe(0);
      expect((fs.statSync(at('a.docx')).mode & 0o777).toString(8)).toBe(mode.toString(8));
    }
  });
});
