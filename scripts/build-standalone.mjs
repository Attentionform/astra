#!/usr/bin/env node
/**
 * Builds the standalone `astra` program: one executable that has the CLI, the MCP server (`astra mcp`) and the worker (`astra --stdio-worker`)
 * with the engine, the style guides and every dependency inside it. It needs neither Node.js nor npm on the machine that runs it.
 * (The validator is a separate file beside it; see `siblingValidator` in packages/ooxml-validator/src/resolve-binary.ts.)
 *
 *   node scripts/build-standalone.mjs [--out <file>] [--target <bun target>]
 *
 * Bun has to be the release that packaging/BUN-NOTICES.md names; ASTRA_ALLOW_OTHER_BUN=1 allows another for a build of your own.
 *
 * Run `npm run build:packages` first: the program bundles the built packages. The default output is dist-standalone/astra-<platform>-<arch>[.exe],
 * the default target is this machine. A bun target such as `bun-linux-arm64` or `bun-windows-x64` builds for another system.
 */
import { build } from 'esbuild';
import { spawnSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, rmSync, readFileSync, readdirSync, statSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

function option(name) {
  const i = process.argv.indexOf(name);
  return i >= 0 ? process.argv[i + 1] : undefined;
}

/** The name, version, licence and licence text of every npm package that has a file among `inputs` (paths from the folder of the run). */
function bundledNotices(inputs) {
  const folders = new Set();
  for (const input of inputs) {
    const found = /^(.*node_modules\/(?:@[^/]+\/)?[^/]+)\//.exec(input.replaceAll('\\', '/'));
    if (found) folders.add(path.resolve(found[1]));
  }
  const entries = new Map();
  for (const folder of folders) {
    const pkg = JSON.parse(readFileSync(path.join(folder, 'package.json'), 'utf8'));
    if (pkg.name.startsWith('@attentionform/')) continue;
    const licence = typeof pkg.license === 'string' ? pkg.license : (pkg.license?.type ?? pkg.licenses?.map((l) => l.type).join(' OR '));
    const texts = readdirSync(folder)
      .filter((f) => /^(licen[sc]e|copying|notice)/i.test(f) && statSync(path.join(folder, f)).isFile())
      .sort()
      .map((f) => readFileSync(path.join(folder, f), 'utf8').trim());
    const author = typeof pkg.author === 'string' ? pkg.author : pkg.author?.name;
    if (!licence && texts.length === 0) throw new Error(`build-standalone: ${pkg.name} states no licence and has no licence file. Remedy: check its terms before it is bundled.`);
    const text = texts.length ? texts.join('\n\n') : `The package has no licence file. Its package.json states the licence above${author ? ` and the author ${author}` : ''}.`;
    entries.set(`${pkg.name}@${pkg.version}`, `${'-'.repeat(80)}\n${pkg.name} ${pkg.version} (${licence ?? 'see the text'})\n${'-'.repeat(80)}\n${text}\n`);
  }
  if (entries.size === 0) throw new Error('build-standalone: no bundled package was found, so the notices would be empty.');
  const sorted = [...entries.keys()].sort().map((k) => entries.get(k));
  return `The astra program includes these npm packages. Their licences and notices follow.\n\n${sorted.join('\n')}`;
}

// The licence notices of the program name one Bun release and its source, so the program is compiled by that one.
const named = /`bun-v(\d+\.\d+\.\d+)`/.exec(readFileSync(path.join(root, 'packaging/BUN-NOTICES.md'), 'utf8'))?.[1];
const found = spawnSync('bun', ['--version'], { encoding: 'utf8' });
if (found.error) {
  console.error(`build-standalone: cannot run bun (${found.error.message}). Install Bun ${named} (https://bun.sh) and retry.`);
  process.exit(1);
}
if (!named || found.status !== 0) {
  console.error(named ? `build-standalone: \`bun --version\` failed: ${found.stderr.trim() || `exit status ${found.status}`}` : 'build-standalone: packaging/BUN-NOTICES.md names no bun release (`bun-vX.Y.Z`).');
  process.exit(1);
}
if (found.stdout.trim() !== named) {
  const said = `build-standalone: packaging/BUN-NOTICES.md names bun ${named}, and this is bun ${found.stdout.trim()}.`;
  if (process.env.ASTRA_ALLOW_OTHER_BUN !== '1') {
    console.error(`${said} Remedy: install bun ${named}, or set ASTRA_ALLOW_OTHER_BUN=1 for a build that is not distributed.`);
    process.exit(1);
  }
  console.warn(`${said} Do not distribute this build.`);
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
  const { metafile } = await build({
    metafile: true,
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
  // The licences of those packages ask for their notices in every copy, and the program is a copy of all of them.
  writeFileSync(`${out}.notices.txt`, bundledNotices(Object.keys(metafile.inputs)));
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
