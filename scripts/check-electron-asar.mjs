// Runs the validator from inside an Electron .asar archive, the way a packaged desktop app does.
//
//   node scripts/check-electron-asar.mjs      (after building @attentionform/ooxml-validator and @attentionform/astra-engine, and its native binary)
//
// It makes a small app (the validator wrapper, the validator binary of this system as its platform package, and a main file), packs it with
// @electron/asar, and runs the main file with Electron in Node mode (ELECTRON_RUN_AS_NODE), which has the same .asar support as the app. Two packs:
//   1. with `--unpack "**/ooxml-validator-*/**"`: the document must validate.
//   2. without it: the failure must name the setting that fixes it (asarUnpack).
import { execFileSync, spawnSync } from 'node:child_process';
import { copyFileSync, cpSync, mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const work = mkdtempSync(join(tmpdir(), 'astra-electron-'));
const failures = [];
const check = (name, condition, detail = '') => {
  if (condition) console.log(`ok   ${name}`);
  else {
    failures.push(name);
    console.error(`FAIL ${name}\n${detail}`);
  }
};
const run = (cmd, args, cwd, env) => execFileSync(cmd, args, { cwd, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'], env: { ...process.env, ...env }, shell: process.platform === 'win32' && cmd === 'npm' });

try {
  const rid = `${process.platform}-${process.arch}`;
  const binName = process.platform === 'win32' ? 'ooxml-validator.exe' : 'ooxml-validator';

  // Electron and the packer, in a folder of their own.
  const tools = join(work, 'tools');
  mkdirSync(tools);
  writeFileSync(join(tools, 'package.json'), '{"name":"tools","version":"1.0.0","private":true}');
  run('npm', ['install', '--no-audit', '--no-fund', 'electron@latest', '@electron/asar@latest'], tools);
  const electron = (await import(pathToFileURL(join(tools, 'node_modules', 'electron', 'index.js')).href)).default;
  const asar = await import(pathToFileURL(join(tools, 'node_modules', '@electron', 'asar', 'lib', 'asar.js')).href).catch(() => import(pathToFileURL(join(tools, 'node_modules', '@electron', 'asar', 'lib', 'index.js')).href));

  // The validator binary that this checkout resolves, and a sample document.
  const { resolveEmbeddedBinary } = await import(pathToFileURL(join(root, 'packages', 'ooxml-validator', 'dist', 'resolve-binary.js')).href);
  const binary = resolveEmbeddedBinary();
  const { DocxParser } = await import(pathToFileURL(join(root, 'packages', 'engine', 'dist', 'index.js')).href);
  const sample = DocxParser.createNewDocument('blank').rezip();

  const makeApp = (name) => {
    const app = join(work, name);
    const modules = join(app, 'node_modules', '@attentionform');
    mkdirSync(join(modules, `ooxml-validator-${rid}`), { recursive: true });
    cpSync(join(root, 'packages', 'ooxml-validator', 'dist'), join(modules, 'ooxml-validator', 'dist'), { recursive: true });
    writeFileSync(join(modules, 'ooxml-validator', 'package.json'), JSON.stringify({ name: '@attentionform/ooxml-validator', version: '0.0.0', type: 'module', main: './dist/index.js', exports: { '.': './dist/index.js' } }));
    writeFileSync(join(modules, `ooxml-validator-${rid}`, 'package.json'), JSON.stringify({ name: `@attentionform/ooxml-validator-${rid}`, version: '0.0.0' }));
    copyFileSync(binary, join(modules, `ooxml-validator-${rid}`, binName));
    writeFileSync(join(app, 'sample.docx'), sample);
    writeFileSync(join(app, 'package.json'), '{"name":"app","version":"1.0.0","main":"main.cjs"}');
    writeFileSync(
      join(app, 'main.cjs'),
      `const fs = require('node:fs');
const path = require('node:path');
(async () => {
  try {
    const { validateBuffer } = await import('@attentionform/ooxml-validator');
    const result = await validateBuffer(fs.readFileSync(path.join(__dirname, 'sample.docx')));
    console.log('RESULT ' + JSON.stringify({ ok: result.ok, errors: result.errors?.length ?? 0 }));
  } catch (e) {
    console.log('FAILED ' + e.message);
  }
  process.exit(0);
})();
`,
    );
    return app;
  };

  const runPacked = async (name, unpack) => {
    const app = makeApp(name);
    const archive = join(work, `${name}.asar`);
    await asar.createPackageWithOptions(app, archive, unpack ? { unpack: '**/ooxml-validator-*/**' } : {});
    const r = spawnSync(electron, [join(archive, 'main.cjs')], { encoding: 'utf8', timeout: 120_000, env: { ...process.env, ELECTRON_RUN_AS_NODE: '1' } });
    return `${r.stdout}\n${r.stderr}`;
  };

  const withUnpack = await runPacked('unpacked-app', true);
  check('a packaged app with the validator unpacked validates a document', /RESULT \{"ok":true/.test(withUnpack), withUnpack);
  const without = await runPacked('packed-app', false);
  check('a packaged app that left the validator in the archive says how to unpack it', /FAILED[\s\S]*asarUnpack/.test(without), without);
} finally {
  rmSync(work, { recursive: true, force: true });
}
if (failures.length) {
  console.error(`\n${failures.length} check(s) failed.`);
  process.exit(1);
}
console.log('the validator runs from a packaged Electron app');
