import { describe, it, expect, vi, afterEach, beforeEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { DocxParser } from '@attentionform/astra-engine';
import { run } from '../../packages/cli/src/cli';

/** `normalize` and `compose` do not replace a file named by `--out` unless `--force` is given, like `batch`. */
let dir: string;
let input: string;
let taken: string;
let markdown: string;
let seen: string[];

beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-out-ow-'));
  input = path.join(dir, 'in.docx');
  taken = path.join(dir, 'taken.docx');
  markdown = path.join(dir, 'more.md');
  fs.writeFileSync(input, DocxParser.createNewDocument('blank').rezip());
  fs.writeFileSync(taken, 'someone else wrote this');
  fs.writeFileSync(markdown, 'More words.\n');
  seen = [];
  vi.spyOn(console, 'log').mockImplementation((...a: unknown[]) => void seen.push(a.join(' ')));
  vi.spyOn(console, 'error').mockImplementation((...a: unknown[]) => void seen.push(a.join(' ')));
});

afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(dir, { recursive: true, force: true });
});

const commands: [string, (extra: string[]) => string[]][] = [
  ['normalize', (extra) => ['normalize', input, ...extra]],
  ['compose', (extra) => ['compose', input, markdown, ...extra]],
];

describe.each(commands)('%s and an existing --out file', (_name, args) => {
  it('refuses and leaves the file as it was', async () => {
    expect(await run(args(['--out', taken]))).toBe(2);
    expect(fs.readFileSync(taken, 'utf8')).toBe('someone else wrote this');
    expect(seen.join('\n')).toContain('refusing to overwrite without --force');
  });

  it('replaces it with --force', async () => {
    expect(await run(args(['--out', taken, '--force']))).toBe(0);
    expect(fs.readFileSync(taken).subarray(0, 2).toString()).toBe('PK');
  });

  it('writes a new --out file, and edits the input in place without --out', async () => {
    const fresh = path.join(dir, 'fresh.docx');
    expect(await run(args(['--out', fresh]))).toBe(0);
    expect(fs.existsSync(fresh)).toBe(true);
    expect(await run(args([]))).toBe(0);
  });
});

describe('the one-command edits', () => {
  it('take --force for an existing --out file', async () => {
    expect(await run(['compose', input, markdown])).toBe(0);
    expect(await run(['replace', input, 'More words.', 'Fewer words.', '--out', taken, '--force'])).toBe(0);
  });
});
