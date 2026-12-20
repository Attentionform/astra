#!/usr/bin/env node
/**
 * Packs the standalone program for one system into a release archive and records its checksum.
 *
 *   node scripts/package-standalone.mjs --target <linux-x64|linux-arm64|darwin-x64|darwin-arm64|win32-x64|win32-arm64>
 *        --binary <astra executable> [--validator <ooxml-validator executable>] [--version <x.y.z>] [--out-dir dist-standalone]
 *
 * The archive is `astra-<version>-<target>.tar.gz` (`.zip` for win32). It holds one folder with `astra`, `ooxml-validator` and the licence
 * files. Without --validator the validator comes from the npm package `@attentionform/ooxml-validator-<target>` of the same version.
 * `SHA256SUMS` in the output folder gets one line per archive (an older line for the same archive is replaced).
 */
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { copyFileSync, chmodSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const TARGETS = ['linux-x64', 'linux-arm64', 'darwin-x64', 'darwin-arm64', 'win32-x64', 'win32-arm64'];

/**
 * The tar to run. On Windows a runner can have GNU tar first on PATH (from Git for Windows), which reads `C:\\dir\\file` as a file on a host named `C`;
 * the tar of Windows itself (bsdtar, in System32) takes Windows paths and also writes zip files.
 */
function tarProgram() {
  if (process.platform !== 'win32') return 'tar';
  const system = path.join(process.env.SystemRoot ?? 'C:\\Windows', 'System32', 'tar.exe');
  return existsSync(system) ? system : 'tar';
}

function option(name) {
  const i = process.argv.indexOf(name);
  return i >= 0 ? process.argv[i + 1] : undefined;
}

function fail(message) {
  console.error(`package-standalone: ${message}`);
  process.exit(1);
}

function run(program, args, cwd) {
  const r = spawnSync(program, args, { cwd, stdio: 'inherit' });
  if (r.error || r.status !== 0) fail(`'${program} ${args.join(' ')}' failed${r.error ? `: ${r.error.message}` : ''}`);
}

const target = option('--target') ?? `${process.platform}-${process.arch}`;
if (!TARGETS.includes(target)) fail(`unknown --target '${target}'. Remedy: use one of ${TARGETS.join(', ')}.`);
const windows = target.startsWith('win32');
const version = option('--version') ?? JSON.parse(readFileSync(path.join(root, 'packages/cli/package.json'), 'utf8')).version;
const binary = option('--binary');
if (!binary || !existsSync(binary)) fail('--binary must name the built astra executable. Remedy: run `npm run build:standalone` first.');
const outDir = path.resolve(option('--out-dir') ?? path.join(root, 'dist-standalone'));
mkdirSync(outDir, { recursive: true });

const work = mkdtempSync(path.join(tmpdir(), 'astra-package-'));
try {
  let validator = option('--validator');
  if (!validator) {
    run('npm', ['pack', `@attentionform/ooxml-validator-${target}@${version}`, '--pack-destination', work, '--silent'], work);
    const tgz = readdirSync(work).find((f) => f.endsWith('.tgz'));
    if (!tgz) fail(`npm gave no package for @attentionform/ooxml-validator-${target}@${version}`);
    run(tarProgram(), ['-xzf', tgz], work);
    validator = path.join(work, 'package', windows ? 'ooxml-validator.exe' : 'ooxml-validator');
  }
  if (!existsSync(validator)) fail(`the validator file '${validator}' does not exist`);

  // The licence files, by the name they have in the archive. A release without one of them breaks the terms of what it holds.
  const notices = {
    LICENSE: path.join(root, 'LICENSE'),
    NOTICE: path.join(root, 'NOTICE'),
    'THIRD_PARTY_NOTICES.md': path.join(root, 'THIRD_PARTY_NOTICES.md'),
    'BUN-NOTICES.md': path.join(root, 'packaging', 'BUN-NOTICES.md'),
    'LGPL-2.0.txt': path.join(root, 'packaging', 'LGPL-2.0.txt'),
    'LGPL-2.1.txt': path.join(root, 'packaging', 'LGPL-2.1.txt'),
    'BUNDLED-NOTICES.txt': `${binary}.notices.txt`,
    'DOTNET-LICENSE.TXT': path.join(path.dirname(validator), 'DOTNET-LICENSE.TXT'),
    'THIRD-PARTY-NOTICES.TXT': path.join(path.dirname(validator), 'THIRD-PARTY-NOTICES.TXT'),
  };
  for (const [as, file] of Object.entries(notices)) {
    if (!existsSync(file)) fail(`the licence file ${as} is missing (${file}). Remedy: build the program with scripts/build-standalone.mjs and the validator with its build:native script; both leave their notices beside them.`);
  }

  const name = `astra-${version}-${target}`;
  const folder = path.join(work, name);
  mkdirSync(folder);
  copyFileSync(binary, path.join(folder, windows ? 'astra.exe' : 'astra'));
  copyFileSync(validator, path.join(folder, windows ? 'ooxml-validator.exe' : 'ooxml-validator'));
  if (!windows) {
    chmodSync(path.join(folder, 'astra'), 0o755);
    chmodSync(path.join(folder, 'ooxml-validator'), 0o755);
  }
  for (const [as, file] of Object.entries(notices)) copyFileSync(file, path.join(folder, as));

  const archive = `${name}.${windows ? 'zip' : 'tar.gz'}`;
  const archivePath = path.join(outDir, archive);
  rmSync(archivePath, { force: true });
  if (!windows) run(tarProgram(), ['-czf', archivePath, '-C', work, name], work);
  else if (process.platform === 'win32') run(tarProgram(), ['-a', '-c', '-f', archivePath, '-C', work, name], work);
  else run('zip', ['-q', '-r', '-X', archivePath, name], work);

  const sum = createHash('sha256').update(readFileSync(archivePath)).digest('hex');
  const sumsPath = path.join(outDir, 'SHA256SUMS');
  const kept = existsSync(sumsPath) ? readFileSync(sumsPath, 'utf8').split('\n').filter((l) => l && !l.endsWith(`  ${archive}`)) : [];
  writeFileSync(sumsPath, `${[...kept, `${sum}  ${archive}`].sort((a, b) => a.split('  ')[1].localeCompare(b.split('  ')[1])).join('\n')}\n`);
  console.log(`package-standalone: wrote ${archivePath}\n${sum}  ${archive}`);
} finally {
  rmSync(work, { recursive: true, force: true });
}
