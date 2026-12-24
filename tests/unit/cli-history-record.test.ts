/** A change made outside ASTra can be recorded from the command line, and the refusal of a revert names that command. */
import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';
import { mkdtempSync, rmSync, copyFileSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { run } from '../../packages/cli/src/cli';

let dir: string;
let file: string;
const out = () => vi.mocked(console.log).mock.calls.map(String).join('\n');
const err = () => vi.mocked(console.error).mock.calls.map(String).join('\n');

beforeEach(async () => {
  dir = mkdtempSync(join(tmpdir(), 'astra-record-'));
  file = join(dir, 'a.docx');
  vi.spyOn(console, 'log').mockImplementation(() => undefined);
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  await run(['create', file]);
  await run(['history', file, '--init']);
  await run(['append', file, 'recorded change']);
  await run(['create', join(dir, 'outside.docx')]);
  copyFileSync(join(dir, 'outside.docx'), file); // another program saves over the file
  vi.mocked(console.log).mockClear();
  vi.mocked(console.error).mockClear();
});
afterEach(() => {
  vi.restoreAllMocks();
  rmSync(dir, { recursive: true, force: true });
});

describe('astra history --record', () => {
  it('is what a refused revert names, and lets the revert go back afterwards', async () => {
    await expect(run(['revert', file, '--steps', '1'])).resolves.toBe(1);
    expect(err()).toContain('--record');
    expect(err()).not.toContain('save_document');
    const outside = readFileSync(file);
    await expect(run(['--json', 'history', file, '--record'])).resolves.toBe(0);
    expect(JSON.parse(out())).toMatchObject({ ok: true, recorded: true });
    expect(readFileSync(file).equals(outside)).toBe(true);
    await expect(run(['revert', file, '--steps', '1'])).resolves.toBe(0);
  });

  it('says so when there is nothing to record, and refuses without a history', async () => {
    await run(['history', file, '--record']);
    vi.mocked(console.log).mockClear();
    await expect(run(['--json', 'history', file, '--record'])).resolves.toBe(0);
    expect(JSON.parse(out())).toMatchObject({ recorded: false });
    await expect(run(['history', join(dir, 'outside.docx'), '--record'])).resolves.toBe(2);
  });
});
