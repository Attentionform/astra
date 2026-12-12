/** `astra doctor` (U21). */
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { spawnSync } from 'child_process';
import { run } from '../../packages/cli/src/cli';
import { previewCheck, previewRemedy } from '../../packages/cli/src/cli/doctor-cmd';

const CLI = path.resolve(__dirname, '../../packages/cli/dist/cli.js');
let dir: string;
let back: string;
let text: string[];
beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-doctor-'));
  back = process.cwd();
  process.chdir(dir);
  text = [];
  const keep = (...a: unknown[]): void => { text.push(a.map(String).join(' ')); };
  vi.spyOn(console, 'log').mockImplementation(keep);
  vi.spyOn(console, 'error').mockImplementation(keep);
  vi.spyOn(process.stdout, 'write').mockImplementation((chunk: unknown) => { keep(chunk); return true; });
  vi.spyOn(process.stderr, 'write').mockImplementation((chunk: unknown) => { keep(chunk); return true; });
});
afterEach(() => { process.chdir(back); vi.restoreAllMocks(); fs.rmSync(dir, { recursive: true, force: true }); });

describe('astra doctor', () => {
  it('checks every piece and passes where reading and editing work', async () => {
    expect(await run(['doctor'])).toBe(0);
    for (const name of ['Word file validator', 'Page images and PDF', 'Version history', 'astra.json']) expect(text.join('\n')).toContain(name);
    expect(fs.readdirSync(dir)).toEqual([]);
  });

  it('fails on an astra.json that cannot be used', async () => {
    fs.writeFileSync(path.join(dir, 'astra.json'), '{');
    expect(await run(['doctor'])).toBe(1);
    expect(text.join('\n')).toContain('BROKEN');
  });

  // A process of its own: the validator is found once in a process.
  it('points at OOXML_VALIDATOR_CLI when that is what cannot run', () => {
    const made = spawnSync(process.execPath, [CLI, 'doctor'], { cwd: dir, encoding: 'utf8', env: { ...process.env, OOXML_VALIDATOR_CLI: path.join(dir, 'nothing') } });
    expect(made.status).toBe(1);
    expect(made.stdout).toContain('fix the path or unset it');
  }, 60_000);

  it('does not make the history folder that it checks', async () => {
    vi.stubEnv('ASTRA_HISTORY_DIR', path.join(dir, 'history', 'deep'));
    try {
      expect(await run(['doctor'])).toBe(0);
      expect(fs.readdirSync(dir)).toEqual([]);
    } finally {
      vi.unstubAllEnvs();
    }
  });

  it('gives the install command of the system', () => {
    expect(previewRemedy('linux', ['soffice', 'pdftoppm'])).toContain('sudo apt install libreoffice poppler-utils');
    expect(previewRemedy('darwin', ['pdftoppm'])).toBe('brew install poppler');
    expect(previewRemedy('win32', ['soffice'])).toContain('winget install TheDocumentFoundation.LibreOffice');
    const check = previewCheck({ available: false, missing: ['soffice'] } as never, 'darwin');
    expect(check).toMatchObject({ state: 'missing', remedy: 'brew install --cask libreoffice' });
  });
});
