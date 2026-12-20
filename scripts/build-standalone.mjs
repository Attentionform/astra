#!/usr/bin/env node
/**
 * Builds the standalone `astra` program: one executable that has the CLI, the MCP server (`astra mcp`) and the worker (`astra --stdio-worker`)
 * with the engine, the style guides and every dependency inside it. It needs neither Node.js nor npm on the machine that runs it.
 * (The validator is a separate file beside it; see `siblingValidator` in packages/ooxml-validator/src/resolve-binary.ts.)
 *
 *   node scripts/build-standalone.mjs [--out <file>] [--target <bun target>]
 *
 * Run `npm run build:packages` first: the program bundles the built packages. The default output is dist-standalone/astra-<platform>-<arch>[.exe],
 * the default target is this machine. A bun target such as `bun-linux-arm64` or `bun-windows-x64` builds for another system.
 */
import { build } from 'esbuild';
import { spawnSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

function option(name) {
  const i = process.argv.indexOf(name);
  return i >= 0 ? process.argv[i + 1] : undefined;
}

const target = option('--target');
const windows = target ? target.includes('windows') : process.platform === 'win32';
const arch = target ? (target.split('-').pop() ?? process.arch) : process.arch;
const system = target ? (target.split('-')[1] ?? process.platform) : process.platform;
const out = path.resolve(option('--out') ?? path.join(root, 'dist-standalone', `astra-${system === 'windows' ? 'win32' : system}-${arch}${windows ? '.exe' : ''}`));
mkdirSync(path.dirname(out), { recursive: true });

const work = mkdtempSync(path.join(tmpdir(), 'astra-standalone-'));
try {
  const bundle = path.join(work, 'astra.mjs');
  await build({
    entryPoints: [path.join(root, 'packages/cli/src/standalone.ts')],
    bundle: true,
    platform: 'node',
    target: 'node22',
    format: 'esm',
    outfile: bundle,
    logLevel: 'warning',
    // The default entry of jsonc-parser is a UMD wrapper whose require() calls no bundler can follow: the program then lacks its parts.
    alias: { 'jsonc-parser': 'jsonc-parser/lib/esm/main.js' },
    // Some dependencies call require(); an ES module has none, so give the bundle one.
    banner: { js: "import { createRequire as __astraCreateRequire } from 'node:module'; const require = __astraCreateRequire(import.meta.url);" },
  });
  const args = ['build', '--compile', bundle, '--outfile', out];
  if (target) args.push(`--target=${target}`);
  const result = spawnSync('bun', args, { stdio: 'inherit' });
  if (result.error) {
    console.error(`build-standalone: cannot run bun (${result.error.message}). Install Bun (https://bun.sh) and retry.`);
    process.exit(1);
  }
  if (result.status !== 0) process.exit(result.status ?? 1);
  console.log(`build-standalone: wrote ${out}`);
} finally {
  rmSync(work, { recursive: true, force: true });
}
