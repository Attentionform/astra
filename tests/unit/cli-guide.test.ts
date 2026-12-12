/** `astra guide list | show | init` (A21). */
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { run } from '../../packages/cli/src/cli';

let dir: string;
let text: string[];
beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-guide-'));
  text = [];
  const keep = (...a: unknown[]): void => { text.push(a.map(String).join(' ')); };
  vi.spyOn(console, 'log').mockImplementation(keep);
  vi.spyOn(console, 'error').mockImplementation(keep);
  vi.spyOn(process.stdout, 'write').mockImplementation((chunk: unknown) => { keep(chunk); return true; });
  vi.spyOn(process.stderr, 'write').mockImplementation((chunk: unknown) => { keep(chunk); return true; });
});
afterEach(() => { vi.restoreAllMocks(); fs.rmSync(dir, { recursive: true, force: true }); });
const shown = (): string => text.join('\n');

describe('astra guide', () => {
  it('lists the bundled guides', async () => {
    expect(await run(['guide', 'list'])).toBe(0);
    for (const name of ['corporate', 'default', 'legal', 'technical']) expect(shown()).toContain(name);
  });

  it('writes a guide that it can show, and keeps an existing file without --force', async () => {
    const file = path.join(dir, 'brand.md');
    expect(await run(['guide', 'init', file])).toBe(0);
    expect(fs.readFileSync(file, 'utf8')).toContain('# Style Guide: brand');
    fs.appendFileSync(file, '\nmine\n');
    expect(await run(['guide', 'init', file])).toBe(2);
    expect(fs.readFileSync(file, 'utf8')).toContain('mine');
    expect(await run(['guide', 'show', file])).toBe(0);
    expect(shown()).toContain('#1E3A8A');
    expect(await run(['guide', 'init', file, '--force'])).toBe(0);
    expect(fs.readFileSync(file, 'utf8')).not.toContain('mine');
  });

  it('refuses a name that is not there, a file that is not Markdown and an unknown flag', async () => {
    expect(await run(['guide', 'show', 'corprate'])).toBe(1);
    expect(shown()).toContain('corporate');
    expect(await run(['guide', 'init', path.join(dir, 'brand.txt')])).toBe(2);
    expect(await run(['guide', 'list', '--all'])).toBe(2);
    expect(fs.readdirSync(dir)).toEqual([]);
  });
});
