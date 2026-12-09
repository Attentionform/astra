import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { execFileSync } from 'node:child_process';
import { copyFileSync, mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

/**
 * A packaged Electron app keeps node_modules inside `app.asar`, where a program cannot be started. The unpacked copy sits in `app.asar.unpacked`.
 * Here a folder named app.asar stands in for the archive (the path logic is the same); scripts/check-electron-asar.mjs runs the real thing on CI.
 */
const DIST = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..', 'dist', 'resolve-binary.js');
const RID = `${process.platform}-${process.arch}`;
const BIN = process.platform === 'win32' ? 'ooxml-validator.exe' : 'ooxml-validator';

let root: string;
const layout = (name: string, unpacked: boolean): string => {
  const app = path.join(root, name, 'resources');
  const wrapper = path.join(app, 'app.asar', 'node_modules', '@attentionform', 'ooxml-validator', 'dist');
  mkdirSync(wrapper, { recursive: true });
  copyFileSync(DIST, path.join(wrapper, 'resolve-binary.js'));
  writeFileSync(path.join(wrapper, '..', 'package.json'), '{"name":"@attentionform/ooxml-validator","type":"module"}');
  const pkgPath = ['node_modules', '@attentionform', `ooxml-validator-${RID}`];
  for (const base of unpacked ? ['app.asar', 'app.asar.unpacked'] : ['app.asar']) {
    const dir = path.join(app, base, ...pkgPath);
    mkdirSync(dir, { recursive: true });
    writeFileSync(path.join(dir, 'package.json'), JSON.stringify({ name: `@attentionform/ooxml-validator-${RID}`, version: '0.0.0' }));
    writeFileSync(path.join(dir, BIN), base === 'app.asar' && unpacked ? '' : 'binary');
  }
  return path.join(wrapper, 'resolve-binary.js');
};
const resolveIn = (script: string): { path?: string; error?: string } => {
  const code = `import(${JSON.stringify(pathToFileURL(script).href)}).then(({ resolveEmbeddedBinary }) => { try { console.log(JSON.stringify({ path: resolveEmbeddedBinary() })); } catch (e) { console.log(JSON.stringify({ error: e.message })); } });`;
  const out = execFileSync(process.execPath, ['--eval', code], { encoding: 'utf8', env: { ...process.env, OOXML_VALIDATOR_CLI: '' } });
  return JSON.parse(out);
};

beforeAll(async () => {
  root = mkdtempSync(path.join(tmpdir(), 'astra-asar-'));
});
afterAll(() => rmSync(root, { recursive: true, force: true }));

describe('the validator in a packaged Electron app', () => {
  it('uses the file in app.asar.unpacked when the archive also lists it', () => {
    const found = resolveIn(layout('unpacked', true));
    expect(found.error).toBeUndefined();
    expect(found.path).toContain('app.asar.unpacked');
    expect(found.path).toMatch(/ooxml-validator(\.exe)?$/);
  });

  it('refuses a validator that was left inside the archive, and says how to unpack it', () => {
    const found = resolveIn(layout('packed', false));
    expect(found.path).toBeUndefined();
    expect(found.error).toMatch(/asarUnpack/);
    expect(found.error).toMatch(/--unpack/);
  });

  it('maps only archive paths, and only when the unpacked file exists', async () => {
    const { toUnpackedPath } = await import('../src/resolve-binary');
    expect(toUnpackedPath('/x/y/ooxml-validator')).toBe('/x/y/ooxml-validator');
    expect(toUnpackedPath('/nowhere/app.asar/node_modules/p/bin')).toBe('/nowhere/app.asar/node_modules/p/bin');
  });
});
