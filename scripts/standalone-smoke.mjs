#!/usr/bin/env node
/**
 * Uses a release archive the way a person does: installs it with the installer of this system into a clean folder, runs the installed program
 * with a PATH that has no Node.js, and uninstalls. The archive and SHA256SUMS come from scripts/package-standalone.mjs.
 *
 *   node scripts/standalone-smoke.mjs --dir <folder with the archive and SHA256SUMS> --version <x.y.z> --target <linux-x64|...>
 *
 * Exits 1 with the first failing step. It sets up a release folder in the layout of GitHub releases, so the installer's own download,
 * checksum and unpack code runs; only the host name is replaced by a file:// URL.
 */
import { spawnSync } from 'node:child_process';
import { readFileSync, copyFileSync, existsSync, mkdirSync, mkdtempSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const option = (name) => {
  const i = process.argv.indexOf(name);
  return i >= 0 ? process.argv[i + 1] : undefined;
};
const dir = option('--dir');
const version = option('--version');
const target = option('--target');
if (!dir || !version || !target) {
  console.error('standalone-smoke: needs --dir, --version and --target.');
  process.exit(1);
}
const windows = target.startsWith('win32');
const exe = (n) => (windows ? `${n}.exe` : n);
let step = 'start';
const check = (condition, what) => {
  step = what;
  if (!condition) {
    console.error(`standalone-smoke: FAILED at: ${what}`);
    process.exit(1);
  }
  console.log(`ok  ${what}`);
};

const work = mkdtempSync(path.join(tmpdir(), 'astra-smoke-'));
try {
  // A release folder in the layout of GitHub releases.
  const release = path.join(work, 'release');
  const tagged = path.join(release, 'download', `v${version}`);
  mkdirSync(tagged, { recursive: true });
  for (const f of [`astra-${version}-${target}.${windows ? 'zip' : 'tar.gz'}`, 'SHA256SUMS']) copyFileSync(path.join(dir, f), path.join(tagged, f));
  mkdirSync(path.join(release, 'latest'));
  try {
    symlinkSync(path.join('..', 'download', `v${version}`), path.join(release, 'latest', 'download'), 'junction');
  } catch {
    // No symlinks (Windows without the right): the smoke pins the version instead.
  }
  const base = pathToFileURL(release).href;
  const bin = path.join(work, 'bin');

  const install = (extra = []) =>
    windows
      ? spawnSync('powershell', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', path.join(root, 'install', 'install.ps1'), '-Version', version, '-Dir', bin, '-NoPath', ...extra], { encoding: 'utf8', env: { ...process.env, ASTRA_DOWNLOAD_BASE: base } })
      : spawnSync('sh', [path.join(root, 'install', 'install.sh'), '--version', version, '--dir', bin, ...extra], { encoding: 'utf8', env: { ...process.env, ASTRA_DOWNLOAD_BASE: base } });

  let r = install(windows ? ['-NoSetup'] : ['--no-setup']);
  check(r.status === 0, `the installer installs the archive (${(r.stderr || r.stdout).trim().split('\n').pop()})`);
  check(existsSync(path.join(bin, exe('astra'))) && existsSync(path.join(bin, exe('ooxml-validator'))), 'the program and the validator are in the folder');
  const licences = ['LICENSE', 'NOTICE', 'THIRD_PARTY_NOTICES.md', 'BUN-NOTICES.md', 'LGPL-2.0.txt', 'LGPL-2.1.txt', 'BUNDLED-NOTICES.txt', 'DOTNET-LICENSE.TXT', 'THIRD-PARTY-NOTICES.TXT'];
  const absent = licences.filter((f) => !existsSync(path.join(bin, 'astra-licenses', f)));
  check(absent.length === 0, `every licence file is installed${absent.length ? ` (missing: ${absent.join(', ')})` : ''}`);

  // Run with a PATH that has no Node.js and no OOXML_VALIDATOR_CLI: the validator must be found beside the program.
  const systemPath = windows ? [process.env.SystemRoot ? path.join(process.env.SystemRoot, 'System32') : 'C:\\Windows\\System32', process.env.SystemRoot ?? 'C:\\Windows'] : ['/usr/bin', '/bin'];
  const env = { ...process.env, PATH: systemPath.join(path.delimiter), ASTRA_EXTRA_DOC_ROOTS: work };
  delete env.OOXML_VALIDATOR_CLI;
  const astra = path.join(bin, exe('astra'));
  const run = (args, input) => spawnSync(astra, args, { cwd: work, encoding: 'utf8', timeout: 120_000, killSignal: 'SIGKILL', env, input });

  r = run(['--version']);
  check(r.status === 0 && r.stdout.trim() === `astra ${version}`, `--version prints astra ${version} (got '${r.stdout.trim()}')`);
  const doc = path.join(work, 'smoke.docx');
  r = run(['create', doc]);
  check(r.status === 0, `create works (${r.stderr.trim()})`);
  r = run(['batch', doc, '--append', 'smoke text']);
  check(r.status === 0, `batch works (${r.stderr.trim()})`);
  r = run(['validate', doc]);
  check(r.status === 0 && !r.signal, `validate uses the validator beside the program and the program exits (${(r.stderr || r.stdout).trim()})`);
  r = run(['search', doc, 'smoke']);
  check(r.status === 0 && r.stdout.includes('smoke text'), 'search finds the text');
  r = run(['create', path.join(work, 'g.docx'), '--style-guide', 'legal']);
  check(r.status === 0, `an embedded style guide works (${r.stderr.trim()})`);
  r = run(['--stdio-worker'], `${JSON.stringify({ id: '1', method: 'ping' })}\n`);
  check(r.status === 0 && r.stdout.includes('"pong":true'), 'the worker answers a ping and exits at the end of input');
  r = run(['mcp', '--version']);
  check(r.status === 0 && /^\d+\.\d+\.\d+/.test(r.stdout.trim()), 'astra mcp --version works');

  // The session daemon is the program started again in the background: it must work from the compiled program, with a Windows pipe or a Unix socket.
  env.ASTRA_SESSION_DIR = path.join(work, 'session');
  r = run(['session', 'open', doc]);
  const sessionId = /^SESSION (sess_\S+)/m.exec(r.stdout)?.[1];
  check(r.status === 0 && sessionId !== undefined, `session open starts the daemon (${(r.stderr || r.stdout).trim()})`);
  r = run(['session', 'batch', sessionId ?? 'none', '-'], JSON.stringify([{ action: 'insert', type: 'paragraph', text: 'session text', anchor: 'end' }]));
  check(r.status === 0, `session batch edits the open document (${(r.stderr || r.stdout).trim()})`);
  r = run(['session', 'save', sessionId ?? 'none']);
  check(r.status === 0, `session save writes the file (${(r.stderr || r.stdout).trim()})`);
  r = run(['session', 'close', sessionId ?? 'none']);
  r = run(['session', 'stop']);
  check(r.status === 0 && r.stdout.includes('stopped'), `session stop ends the daemon (${(r.stderr || r.stdout).trim()})`);
  r = run(['search', doc, 'session text']);
  check(r.status === 0 && r.stdout.includes('session text'), 'the text saved by the session is in the file');

  // Upgrade in place (the same version again), this time connecting an assistant, then uninstall.
  // A home of its own, so that no settings of the machine that runs this are touched.
  const home = path.join(work, 'home');
  mkdirSync(path.join(home, '.cursor'), { recursive: true });
  mkdirSync(path.join(home, 'My Documents'), { recursive: true });
  process.env.HOME = home;
  process.env.USERPROFILE = home;
  const folder = path.join(home, 'My Documents');
  r = install(windows ? ['-Assistants', 'cursor', '-AllowedDir', folder] : ['--assistants', 'cursor', '--allowed-dir', folder]);
  check(r.status === 0, 'running the installer again works');
  const settings = path.join(home, '.cursor', 'mcp.json');
  const entry = existsSync(settings) ? JSON.parse(readFileSync(settings, 'utf8')).mcpServers?.astra : undefined;
  check(entry?.args?.at(-1) === folder && existsSync(entry.command), `setup adds the server with the folder to the assistant (${(r.stdout || r.stderr).trim().split('\n').slice(-6).join(' | ')})`);
  check(existsSync(path.join(home, '.cursor', 'skills', 'astra', 'SKILL.md')), 'setup installs the skill');
  // `astra update`: an older copy on PATH is brought to the release by the release's own installer, and the skill follows. The older copy is
  // a one-line program compiled here; the assistants and settings are those of the home of this smoke.
  for (const script of ['install.sh', 'install.ps1']) copyFileSync(path.join(root, 'install', script), path.join(tagged, script));
  const older = path.join(work, 'older');
  mkdirSync(older);
  writeFileSync(path.join(work, 'older.js'), 'console.log("astra 0.0.1");\n');
  const compiled = spawnSync('bun', ['build', '--compile', path.join(work, 'older.js'), '--outfile', path.join(older, exe('astra'))], { encoding: 'utf8', shell: windows });
  if (compiled.status === 0 && existsSync(path.join(release, 'latest', 'download'))) {
    copyFileSync(path.join(bin, exe('ooxml-validator')), path.join(older, exe('ooxml-validator')));
    const skill = path.join(home, '.cursor', 'skills', 'astra', 'SKILL.md');
    writeFileSync(skill, readFileSync(skill, 'utf8').replace(/astra-version: "[^"]*"/, 'astra-version: "0.0.1"'));
    Object.assign(env, { HOME: home, USERPROFILE: home, APPDATA: path.join(home, 'AppData'), LOCALAPPDATA: path.join(home, 'Local'), XDG_CONFIG_HOME: path.join(home, '.config'), ASTRA_INSTALL_DIR: bin, ASTRA_DOWNLOAD_BASE: base });
    env.PATH = [older, ...systemPath].join(path.delimiter);
    delete env.Path;
    r = run(['update', '--check']);
    check(r.status === 0 && r.stdout.includes(`will change to ${version}`), `update --check names the older copy (${(r.stdout || r.stderr).trim().split('\n').join(' | ')})`);
    check((r.stdout.match(/installed program:/g) ?? []).length === 2, 'each program is listed once');
    check(spawnSync(path.join(older, exe('astra')), ['--version'], { encoding: 'utf8' }).stdout.trim() === 'astra 0.0.1', 'update --check changes nothing');
    r = run(['update', '--yes']);
    check(r.status === 0, `update --yes succeeds (${(r.stderr || r.stdout).trim().split('\n').slice(-4).join(' | ')})`);
    check(spawnSync(path.join(older, exe('astra')), ['--version'], { encoding: 'utf8' }).stdout.trim() === `astra ${version}`, 'the older copy is now this release');
    check(readFileSync(skill, 'utf8').includes(`astra-version: "${version}"`), 'the skill is refreshed');
  } else {
    console.log('skip update: needs bun and a latest/download folder');
  }

  r = windows
    ? spawnSync('powershell', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', path.join(root, 'install', 'install.ps1'), '-Uninstall', '-Dir', bin, '-NoPath'], { encoding: 'utf8' })
    : spawnSync('sh', [path.join(root, 'install', 'install.sh'), '--uninstall', '--dir', bin], { encoding: 'utf8' });
  check(r.status === 0 && !existsSync(path.join(bin, exe('astra'))) && !existsSync(path.join(bin, exe('ooxml-validator'))), 'uninstall removes both files');
  check(JSON.parse(readFileSync(settings, 'utf8')).mcpServers?.astra === undefined && !existsSync(path.join(home, '.cursor', 'skills', 'astra')), 'uninstall takes the server and the skill out of the assistant');
  console.log(`standalone-smoke: all steps passed for ${target}`);
} catch (err) {
  console.error(`standalone-smoke: error at '${step}': ${err instanceof Error ? err.message : String(err)}`);
  process.exit(1);
} finally {
  rmSync(work, { recursive: true, force: true });
}
