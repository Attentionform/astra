// Adapted from xarsh/ooxml-validator (MIT). See LICENSE-MIT-xarsh.

import { describe, it, expect } from 'vitest';
import { execFile } from 'node:child_process';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { promisify } from 'node:util';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

const execFileAsync = promisify(execFile);
// A file:// URL, because the child process imports it and a Windows path such as D:\... is not a valid import specifier.
const RESOLVE = pathToFileURL(fileURLToPath(new URL('../dist/resolve-binary.js', import.meta.url))).href;

async function resolveAs(platform: string, arch: string): Promise<{ path?: string; error?: string; code?: string; remedy?: string }> {
  const script = `
    Object.defineProperty(process, 'platform', { value: ${JSON.stringify(platform)} });
    Object.defineProperty(process, 'arch', { value: ${JSON.stringify(arch)} });
    import(${JSON.stringify(RESOLVE)}).then(({ resolveEmbeddedBinary }) => {
      try {
        console.log(JSON.stringify({ path: resolveEmbeddedBinary() }));
      } catch (e) {
        console.log(JSON.stringify({ error: e.message, code: e.code, remedy: e.remedy }));
      }
    });
  `;
  const { stdout } = await execFileAsync(process.execPath, ['--eval', script], { env: { ...process.env, OOXML_VALIDATOR_CLI: '' } });
  return JSON.parse(stdout);
}

describe('resolveEmbeddedBinary', () => {
  it('each supported platform maps to its own package and executable name', async () => {
    const expected = [
      ['darwin', 'arm64', '@attentionform/ooxml-validator-darwin-arm64/ooxml-validator'],
      ['darwin', 'x64', '@attentionform/ooxml-validator-darwin-x64/ooxml-validator'],
      ['linux', 'arm64', '@attentionform/ooxml-validator-linux-arm64/ooxml-validator'],
      ['linux', 'x64', '@attentionform/ooxml-validator-linux-x64/ooxml-validator'],
      ['win32', 'arm64', '@attentionform/ooxml-validator-win32-arm64/ooxml-validator.exe'],
      ['win32', 'x64', '@attentionform/ooxml-validator-win32-x64/ooxml-validator.exe'],
    ] as const;

    for (const [platform, arch, specifier] of expected) {
      const { path: raw, error } = await resolveAs(platform, arch);
      const path = raw?.replace(/\\/g, '/'); // Windows paths use backslashes
      const isResolved =
        path?.endsWith(specifier.replace('@attentionform/', '')) ||
        (path && path.includes('native/out/')) ||
        error?.includes(specifier);
      expect(isResolved).toBe(true);
    }
  });

  it('a missing platform package says how to get it', async () => {
    const { error, code, remedy } = await resolveAs('win32', 'arm64');
    if (error === undefined) return; // this checkout has that program
    expect(code).toBe('E_DEPENDENCY');
    expect(remedy).toContain('npm install @attentionform/ooxml-validator-win32-arm64');
    expect(remedy).toContain('OOXML_VALIDATOR_CLI');
  });

  it('an unsupported platform says so by name', async () => {
    const { error } = await resolveAs('freebsd', 'ppc64');
    expect(String(error)).toMatch(/No embedded OOXML validator binary for platform: freebsd ppc64/);
  });

  it('env override sets platformPackage to env:OOXML_VALIDATOR_CLI', async () => {
    const { stdout } = await execFileAsync(process.execPath, [
      '--eval',
      `
        process.env.OOXML_VALIDATOR_CLI = '/custom/path/bin';
        import(${JSON.stringify(RESOLVE)}).then(({ resolveBinaryDetails }) => {
          console.log(JSON.stringify(resolveBinaryDetails()));
        });
      `,
    ]);
    const res = JSON.parse(stdout);
    expect(res.binaryPath).toBe('/custom/path/bin');
    expect(res.platformPackage).toBe('env:OOXML_VALIDATOR_CLI');
  });

  describe('beside the executable (standalone install)', () => {
    const binName = process.platform === 'win32' ? 'ooxml-validator.exe' : 'ooxml-validator';

    async function inDir(exe: string, withValidator: boolean, env: Record<string, string> = {}) {
      const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-sibling-'));
      try {
        const execPath = path.join(dir, exe);
        fs.writeFileSync(execPath, '');
        if (withValidator) fs.writeFileSync(path.join(dir, binName), '');
        const script = `
          import(${JSON.stringify(RESOLVE)}).then(({ resolveBinaryDetails }) => {
            try { console.log(JSON.stringify(resolveBinaryDetails({ execPath: ${JSON.stringify(execPath)} }))); }
            catch (e) { console.log(JSON.stringify({ error: e.message })); }
          });
        `;
        const { stdout } = await execFileAsync(process.execPath, ['--eval', script], { env: { ...process.env, OOXML_VALIDATOR_CLI: '', ...env } });
        return { result: JSON.parse(stdout) as { binaryPath?: string; platformPackage?: string; error?: string }, dir };
      } finally {
        fs.rmSync(dir, { recursive: true, force: true });
      }
    }

    it('a standalone executable finds the validator next to it', async () => {
      const { result, dir } = await inDir('astra', true);
      expect(result.platformPackage).toBe('sibling:execPath');
      expect(result.binaryPath).toBe(path.join(dir, binName));
    });

    it('a plain node or bun never looks beside itself', async () => {
      for (const runtime of ['node', 'bun', 'nodejs']) {
        const { result } = await inDir(runtime, true);
        expect(result.platformPackage, runtime).not.toBe('sibling:execPath');
      }
    });

    it('OOXML_VALIDATOR_CLI still comes first', async () => {
      const { result } = await inDir('astra', true, { OOXML_VALIDATOR_CLI: '/custom/validator' });
      expect(result.platformPackage).toBe('env:OOXML_VALIDATOR_CLI');
    });

    it('without a validator beside it, the usual places are tried', async () => {
      const { result } = await inDir('astra', false);
      expect(result.platformPackage).not.toBe('sibling:execPath');
    });
  });
});
