// `astra update`: which copies it finds, what it changes, and what it leaves alone. The installs here are made of shell scripts that stand in
// for the program, npm and the install script.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { cmdUpdate, terminalNotice } from '../../packages/cli/src/cli/update-cmd';
import { cmdSetup } from '../../packages/cli/src/cli/setup-cmd';
import { findCopies } from '../../packages/cli/src/cli/copies';
import { currentCommand, register, type Env } from '../../packages/cli/src/cli/mcp-register';
import { assistantNotice, installOf, newerVersion, npmCommand, readState, refreshState, releaseBase, releaseFile, serverUpdateCheck, stateFile, writeState } from '../../packages/mcp-server/src/update-check';

vi.mock('../../packages/cli/src/cli/doctor-cmd', () => ({ doctorChecks: async () => [], printChecks: () => undefined }));

let home: string;
let env: Env;
let said: string[];
const out = { json: false, verbose: false } as never;
const text = () => said.join('\n');

function write(file: string, content: string): string {
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, content);
  fs.chmodSync(file, 0o755);
  return file;
}

/** A standalone install: the program and, beside it, the validator. */
function standalone(dir: string, version: string): string {
  write(path.join(dir, 'ooxml-validator'), '#!/bin/sh\n');
  return write(path.join(dir, 'astra'), `#!/bin/sh\n[ "$1" = --version ] && echo "astra ${version}" || echo "$@" >> "$HOME/ran"\n`);
}

/** A global npm install with its own stand-in for npm, which writes the version it is asked for. */
function npmGlobal(prefix: string, version: string): string {
  const pkg = path.join(prefix, 'lib', 'node_modules', '@attentionform', 'astra');
  write(path.join(pkg, 'package.json'), JSON.stringify({ name: '@attentionform/astra', version }));
  const script = write(path.join(pkg, 'dist', 'cli.js'), '');
  write(path.join(prefix, 'bin', 'node'), '#!/bin/sh\nexec "$REAL_NODE" "$@"\n');
  if (!fs.existsSync(path.join(prefix, 'bin', 'astra'))) fs.symlinkSync(script, path.join(prefix, 'bin', 'astra'));
  write(
    path.join(prefix, 'lib', 'node_modules', 'npm', 'bin', 'npm-cli.js'),
    `const fs=require('fs'),a=process.argv.slice(2);if(a[0]==='view')console.log('9.9.9');else fs.writeFileSync(${JSON.stringify(path.join(pkg, 'package.json'))},JSON.stringify({version:a.at(-1).split('@').at(-1)}));`,
  );
  return script;
}

beforeEach(() => {
  home = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'astra-update-test-')));
  const releases = path.join(home, 'releases');
  write(path.join(releases, 'latest', 'download', 'SHA256SUMS'), `${'0'.repeat(64)}  astra-9.9.9-linux-x64.tar.gz\n`);
  write(
    path.join(releases, 'download', 'v9.9.9', 'install.sh'),
    '#!/bin/sh\n# args: --version V --dir D --no-setup\nprintf \'#!/bin/sh\\n[ "$1" = --version ] && echo "astra %s" || echo "$@" >> "$HOME/ran"\\n\' "$2" > "$4/astra"\n',
  );
  env = { home, platform: 'linux', vars: { HOME: home, PATH: `${path.join(home, 'bin')}:/usr/bin:/bin`, ASTRA_DOWNLOAD_BASE: `file://${releases}`, ASTRA_INSTALL_DIR: path.join(home, 'bin'), REAL_NODE: process.execPath } };
  fs.mkdirSync(path.join(home, '.cursor'), { recursive: true });
  said = [];
  vi.spyOn(console, 'log').mockImplementation((line: string) => void said.push(String(line)));
  vi.spyOn(console, 'error').mockImplementation((line: string) => void said.push(String(line)));
  vi.spyOn(process.stdout, 'write').mockImplementation((chunk: unknown) => (said.push(String(chunk)), true));
  vi.spyOn(process.stderr, 'write').mockImplementation((chunk: unknown) => (said.push(String(chunk)), true));
});

afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(home, { recursive: true, force: true });
});

const versionIn = (script: string) => JSON.parse(fs.readFileSync(path.join(script, '..', '..', 'package.json'), 'utf8')).version;

describe.skipIf(process.platform === 'win32')('astra update', () => {
  let program: string;
  let script: string;
  let node: string;

  beforeEach(() => {
    program = standalone(path.join(home, 'bin'), '0.6.0');
    script = npmGlobal(path.join(home, 'npm'), '0.6.0');
    node = path.join(home, 'npm', 'bin', 'node');
    register('cursor', [node, script, 'mcp', '--allowed-dir', home], env);
  });

  it('finds the program on PATH and the npm install that an assistant starts, and not another program called astra', () => {
    write(path.join(home, 'other', 'astra'), '#!/bin/sh\necho "DataStax astra 1.0.0"\n');
    env.vars.PATH = `${path.join(home, 'other')}:${env.vars.PATH}`;
    const copies = findCopies(env, [program], '0.6.0');
    expect(copies.map((c) => c.kind).sort()).toEqual(['npm-global', 'standalone']);
    // The other program is what the terminal runs, so no copy of ASTra is.
    expect(copies.flatMap((c) => c.usedBy)).not.toContain('terminal');
    expect(copies.find((c) => c.kind === 'npm-global')!.usedBy).toEqual(['Cursor']);
  });

  it('changes nothing without a terminal and without --yes', async () => {
    expect(await cmdUpdate(out, [], env, null, [program])).toBe(2);
    expect(fs.readFileSync(program, 'utf8')).toContain('0.6.0');
    expect(versionIn(script)).toBe('0.6.0');
  });

  it('--check lists the copies and the new version and changes nothing', async () => {
    expect(await cmdUpdate(out, ['--check'], env, null, [program])).toBe(0);
    expect(text()).toContain('will change to 9.9.9');
    expect(versionIn(script)).toBe('0.6.0');
  });

  it('--yes updates each copy by its own way and refreshes the skill with the new program', async () => {
    write(path.join(home, '.cursor', 'skills', 'astra', 'SKILL.md'), '---\n  astra-version: "0.6.0"\n---\n');
    expect(await cmdUpdate(out, ['--yes'], env, null, [program])).toBe(0);
    expect(fs.readFileSync(program, 'utf8')).toContain('9.9.9');
    expect(versionIn(script)).toBe('9.9.9');
    expect(fs.readFileSync(path.join(home, 'ran'), 'utf8')).toContain('skill install --agent cursor');
    expect(text()).toContain('Restart your AI assistants');
  });

  it('updates the copy that runs now when it was started through the link npm puts on PATH', async () => {
    const link = path.join(home, 'npm', 'bin', 'astra');
    // As under Debian, where Node is also called nodejs.
    const nodejs = write(path.join(home, 'npm', 'bin', 'nodejs'), '#!/bin/sh\nexec "$REAL_NODE" "$@"\n');
    expect(await cmdUpdate(out, ['--yes'], env, null, [nodejs, link])).toBe(0);
    expect(versionIn(script)).toBe('9.9.9');
    expect(findCopies(env, [nodejs, link], '9.9.9').filter((c) => c.kind === 'npm-global')).toHaveLength(1);
  });

  it('--this-only leaves the other copy', async () => {
    expect(await cmdUpdate(out, ['--yes', '--this-only'], env, null, [program])).toBe(0);
    expect(versionIn(script)).toBe('0.6.0');
    expect(fs.readFileSync(program, 'utf8')).toContain('9.9.9');
  });

  it('asks in a terminal, and a no changes nothing', async () => {
    expect(await cmdUpdate(out, [], env, async () => 'n', [program])).toBe(0);
    expect(versionIn(script)).toBe('0.6.0');
  });

  it('says how to change an entry that runs a pinned version through npx', async () => {
    env.vars.PATH = `${path.join(home, 'npm', 'bin')}:${env.vars.PATH}`;
    register('cursor', ['npx', '-y', '@attentionform/astra-mcp-server@0.6.0'], env);
    expect(await cmdUpdate(out, ['--check'], env, null, [program])).toBe(0);
    expect(text()).toContain('change @attentionform/astra-mcp-server@0.6.0 to @attentionform/astra-mcp-server@9.9.9');
  });

  it('says so and changes nothing when the newest version cannot be read', async () => {
    env.vars.ASTRA_DOWNLOAD_BASE = `file://${path.join(home, 'nowhere')}`;
    fs.rmSync(path.join(home, 'npm'), { recursive: true });
    expect(await cmdUpdate(out, ['--yes'], env, null, [program])).not.toBe(0);
    expect(fs.readFileSync(program, 'utf8')).toContain('0.6.0');
  });
});

describe.skipIf(process.platform === 'win32')('astra setup with a second copy', () => {
  let program: string;
  let script: string;
  const setUpCursor = (ask: ((question: string) => Promise<string>) | null) => cmdSetup(out, ['--assistants', 'cursor', '--yes'], env, ask, [program]);

  beforeEach(() => {
    program = standalone(path.join(home, 'bin'), '0.6.0');
    script = npmGlobal(path.join(home, 'npm'), '0.6.0');
    env.vars.PATH = `${path.join(home, 'npm', 'bin')}:${env.vars.PATH}`;
    register('cursor', [path.join(home, 'npm', 'bin', 'node'), script, 'mcp', '--allowed-dir', home], env);
  });

  it('removes the other copy on a yes, and moves the entry that started it', async () => {
    fs.writeFileSync(path.join(home, 'npm', 'lib', 'node_modules', 'npm', 'bin', 'npm-cli.js'), `require('fs').rmSync(${JSON.stringify(path.dirname(path.dirname(script)))},{recursive:true})`);
    expect(await setUpCursor(async (q) => (q.startsWith('Remove') ? 'y' : ''))).toBe(0);
    expect(fs.existsSync(script)).toBe(false);
    expect(currentCommand('cursor', env)!.join(' ')).not.toContain(script);
    expect(currentCommand('cursor', env)!.slice(-2)).toEqual(['--allowed-dir', home]);
  });

  it('keeps both on a no, and does not ask again', async () => {
    let asked = 0;
    const no = async (q: string) => (q.startsWith('Remove') ? (asked++, 'n') : '');
    await setUpCursor(no);
    await setUpCursor(no);
    expect(asked).toBe(1);
    expect(fs.existsSync(script)).toBe(true);
  });

  it('without a terminal names both and removes nothing', async () => {
    await setUpCursor(null);
    expect(text()).toContain('more than one copy');
    expect(fs.existsSync(script)).toBe(true);
  });
});

describe.skipIf(process.platform === 'win32')('the notice about a new version', () => {
  it('shows once a day at a terminal, from the last check, and not after --notice off', async () => {
    const program = standalone(path.join(home, 'bin'), '0.0.1');
    const file = stateFile(env.vars, env.home, env.platform);
    write(file, JSON.stringify({ channels: { release: { latest: '9.9.9', checkedAt: Date.now() } } }));
    terminalNotice(out, 'inspect', env, [program], true);
    terminalNotice(out, 'inspect', env, [program], true);
    expect(said.filter((line) => line.includes('version 9.9.9 is available'))).toHaveLength(1);
    said.length = 0;
    await cmdUpdate(out, ['--notice', 'off'], env, null, [program]);
    writeState({ channels: { release: { latest: '9.9.9', checkedAt: Date.now() } } }, file);
    terminalNotice(out, 'inspect', env, [program], true);
    expect(text()).not.toContain('is available');
  });

  it('is not shown in a script, under CI or with --json', () => {
    const program = standalone(path.join(home, 'bin'), '0.0.1');
    write(stateFile(env.vars, env.home, env.platform), JSON.stringify({ channels: { release: { latest: '9.9.9', checkedAt: Date.now() } } }));
    terminalNotice(out, 'inspect', env, [program], false);
    terminalNotice({ json: true } as never, 'inspect', env, [program], true);
    terminalNotice(out, 'inspect', { ...env, vars: { ...env.vars, CI: '1' } }, [program], true);
    expect(said).toEqual([]);
  });

  it('a server checks its own channel once, and gives the assistant the line', async () => {
    const script = npmGlobal(path.join(home, 'npm'), '0.6.0');
    const lines: string[] = [];
    const vars = { ...env.vars, HOME: home, XDG_CONFIG_HOME: path.join(home, 'config') };
    await serverUpdateCheck('0.6.0', (line) => lines.push(line), vars, [path.join(home, 'npm', 'bin', 'node'), script]);
    expect(lines).toHaveLength(1);
    expect(lines[0]).toContain('ASTra 9.9.9 is available');
    expect(lines[0]).toContain('astra update --yes');
  });

  it('only a version number from the channel reaches the line', () => {
    const file = path.join(home, 'x', 'node_modules', '@attentionform', 'astra', 'dist', 'cli.js');
    expect(installOf(['node', file], 'linux').kind).toBe('npm-project');
    expect(assistantNotice({ kind: 'npx', file }, '0.6.0', '9.9.9')).toContain('npx');
  });
});

describe.skipIf(process.platform === 'win32')('which install a program is', () => {
  const script = (...parts: string[]) => write(path.join(home, ...parts, 'node_modules', '@attentionform', 'astra', 'dist', 'cli.js'), '');
  const kindOf = (file: string) => installOf(['node', file], 'linux').kind;

  it('is not a global npm install without the link npm puts in bin', () => {
    expect(kindOf(script('repo', 'lib'))).toBe('npm-project');
  });

  it('knows the global folders of pnpm and yarn, and the throwaway runs', () => {
    expect(kindOf(script('.local', 'share', 'pnpm', 'global', '5', '.pnpm', 'x'))).toBe('pnpm');
    expect(kindOf(script('.config', 'yarn', 'global'))).toBe('yarn');
    expect(kindOf(script('cache', 'pnpm', 'dlx', 'abc'))).toBe('npx');
    expect(kindOf(script('tmp', 'bunx-1000-astra'))).toBe('npx');
  });

  it('keeps the package of an npx run', () => {
    const file = write(path.join(home, '_npx', 'a', 'node_modules', '@attentionform', 'astra-mcp-server', 'dist', 'index.js'), '');
    expect(installOf(['node', file], 'linux')).toMatchObject({ kind: 'npx', pkg: '@attentionform/astra-mcp-server' });
  });

  it('finds npm where Homebrew keeps it, beside the link to Node and not beside Node itself', () => {
    const real = write(path.join(home, 'brew', 'Cellar', 'node', '22', 'bin', 'node'), '#!/bin/sh\n');
    const cli = write(path.join(home, 'brew', 'lib', 'node_modules', 'npm', 'bin', 'npm-cli.js'), '');
    fs.mkdirSync(path.join(home, 'brew', 'bin'), { recursive: true });
    fs.symlinkSync(real, path.join(home, 'brew', 'bin', 'node'));
    expect(npmCommand(path.join(home, 'brew', 'bin', 'node'))).toEqual([path.join(home, 'brew', 'bin', 'node'), cli]);
  });

  it('does not give one channel the version that another one saw', async () => {
    const file = stateFile(env.vars, env.home, env.platform);
    writeState({ channels: { release: { latest: '9.9.9' } } }, file);
    env.vars.ASTRA_DOWNLOAD_BASE = `file://${path.join(home, 'nowhere')}`;
    await refreshState({ kind: 'npm-global', pkg: '@attentionform/astra-mcp-server', file: 'x' }, env.vars, file, '/nowhere/node');
    expect(newerVersion({ kind: 'npm-global', pkg: '@attentionform/astra-mcp-server', file: 'x' }, '99.0.0', readState(file))).toBeNull();
    expect(readState(file).channels?.release.latest).toBe('9.9.9');
  });

  it('gives the server the line from the last check before it asks again', async () => {
    const cli = npmGlobal(path.join(home, 'npm'), '0.6.0');
    const vars = { ...env.vars, HOME: home };
    writeState({ channels: { '@attentionform/astra': { latest: '8.0.0', checkedAt: 0 } } }, stateFile(vars, home, 'linux'));
    const lines: string[] = [];
    await serverUpdateCheck('0.6.0', (line) => lines.push(line), vars, [path.join(home, 'npm', 'bin', 'node'), cli]);
    expect(lines.map((l) => /ASTra (\S+) is/.exec(l)![1])).toEqual(['8.0.0', '9.9.9']);
  });
});

describe.skipIf(process.platform === 'win32')('the entries of assistants as copies', () => {
  it('is no copy when the Node that would run it is gone', () => {
    const cli = npmGlobal(path.join(home, 'npm'), '0.6.0');
    register('cursor', [path.join(home, 'gone', 'node'), cli, 'mcp'], env);
    env.vars.PATH = '';
    expect(findCopies(env, [standalone(path.join(home, 'bin'), '0.6.0')], '0.6.0')).toHaveLength(1);
  });

  it('reads a Windows entry that runs the .cmd shim as the npm package behind it', () => {
    const dir = path.join(home, 'win');
    const cli = write(path.join(dir, 'node_modules', '@attentionform', 'astra', 'dist', 'cli.js'), '');
    write(path.join(dir, 'node_modules', '@attentionform', 'astra', 'package.json'), '{"version":"0.6.0"}');
    const shim = write(path.join(dir, 'astra.cmd'), '');
    const windows = { ...env, platform: 'win32' as const, vars: { ...env.vars, PATH: '' } };
    register('cursor', [shim, 'mcp'], windows);
    const copy = findCopies(windows, [standalone(path.join(home, 'bin'), '0.6.0')], '0.6.0').find((c) => c.usedBy.includes('Cursor'))!;
    expect(copy).toMatchObject({ kind: 'npm-global', file: cli });
  });

  it('does not call a shadowed copy the one of the terminal', () => {
    write(path.join(home, 'other', 'astra'), '#!/bin/sh\n');
    const program = standalone(path.join(home, 'bin'), '0.6.0');
    env.vars.PATH = `${path.join(home, 'other')}:${path.join(home, 'bin')}`;
    expect(findCopies(env, [program], '0.6.0')[0].usedBy).not.toContain('terminal');
  });

  it('counts one program once, under whatever names it is reached', () => {
    const program = standalone(path.join(home, 'bin'), '0.6.0');
    fs.mkdirSync(path.join(home, 'alias'));
    for (const name of ['astra', 'ooxml-validator']) fs.linkSync(path.join(home, 'bin', name), path.join(home, 'alias', name));
    env.vars.PATH = path.join(home, 'alias');
    const copies = findCopies(env, [program], '0.6.0');
    expect(copies).toHaveLength(1);
    expect(copies[0]).toMatchObject({ self: true, usedBy: ['terminal'] });
  });

  it('keeps the other flags of an entry that setup moves', async () => {
    const program = standalone(path.join(home, 'bin'), '0.6.0');
    const cli = npmGlobal(path.join(home, 'npm'), '0.6.0');
    fs.writeFileSync(path.join(home, 'npm', 'lib', 'node_modules', 'npm', 'bin', 'npm-cli.js'), '');
    env.vars.PATH = `${path.join(home, 'npm', 'bin')}:/usr/bin:/bin`;
    register('gemini', [path.join(home, 'npm', 'bin', 'node'), cli, 'mcp', '--strict-validation', '--allowed-dir', home], env);
    expect(await cmdSetup(out, ['--assistants', 'cursor', '--allowed-dir', home], env, async (q) => (q.startsWith('Remove') ? 'y' : ''), [program])).toBe(0);
    expect(currentCommand('gemini', env)!.slice(-4)).toEqual(['mcp', '--strict-validation', '--allowed-dir', home]);
    expect(currentCommand('gemini', env)).not.toContain(cli);
  });
});

describe.skipIf(process.platform === 'win32')('findings of the second review', () => {
  const at = (...parts: string[]) => write(path.join(home, ...parts, 'node_modules', '@attentionform', 'astra', 'dist', 'cli.js'), '');

  it('takes only our two package names for a package, so that no other text reaches the npm command', () => {
    const file = write(path.join(home, 'x', 'node_modules', '@attentionform', 'astra&calc', 'dist', 'cli.js'), '');
    expect(installOf(['node', file], 'linux')).toMatchObject({ kind: 'source' });
    expect(installOf(['node', file], 'linux').pkg).toBeUndefined();
  });

  it('does not take a folder that is only named like a cache or a global folder for one', () => {
    expect(installOf(['node', at('dlx', 'app')], 'linux').kind).toBe('npm-project');
    expect(installOf(['node', at('xfs-tools')], 'linux').kind).toBe('npm-project');
    expect(installOf(['node', at('global', 'app', 'node_modules', '.pnpm', 'x')], 'linux').kind).toBe('npm-project');
    expect(installOf(['node', at('tmp', 'xfs-0a1b2c3d', 'dlx-991')], 'linux').kind).toBe('npx');
    // pnpm on Windows keeps its `dlx` runs under `pnpm-cache`.
    expect(installOf(['node', at('AppData', 'Local', 'pnpm-cache', 'dlx', 'abc')], 'linux').kind).toBe('npx');
  });

  it('is no copy when the script of an entry is gone', () => {
    register('cursor', [process.execPath, path.join(home, 'gone', 'node_modules', '@attentionform', 'astra', 'dist', 'cli.js'), 'mcp'], env);
    env.vars.PATH = '';
    expect(findCopies(env, [standalone(path.join(home, 'bin'), '0.6.0')], '0.6.0')).toHaveLength(1);
  });

  it('reads the script that a .cmd shim of pnpm runs', () => {
    const dir = path.join(home, 'pnpm');
    const cli = write(path.join(dir, 'global', '5', '.pnpm', 'x', 'node_modules', '@attentionform', 'astra', 'dist', 'cli.js'), '');
    write(path.join(cli, '..', '..', 'package.json'), '{"version":"0.6.0"}');
    const shim = write(path.join(dir, 'astra.cmd'), '@ECHO off\r\n"%~dp0\\global\\5\\.pnpm\\x\\node_modules\\@attentionform\\astra\\dist\\cli.js" %*\r\n');
    const windows = { ...env, platform: 'win32' as const, vars: { ...env.vars, PATH: '' } };
    register('cursor', [shim, 'mcp'], windows);
    expect(findCopies(windows, [standalone(path.join(home, 'bin'), '0.6.0')], '0.6.0').find((c) => c.usedBy.includes('Cursor'))).toMatchObject({ kind: 'pnpm', file: cli });
  });

  it('moves an entry that reaches a removed copy under another name', async () => {
    const program = standalone(path.join(home, 'bin'), '0.6.0');
    standalone(path.join(home, 'old'), '0.5.0');
    fs.mkdirSync(path.join(home, 'alias'));
    for (const name of ['astra', 'ooxml-validator']) fs.linkSync(path.join(home, 'old', name), path.join(home, 'alias', name));
    env.vars.PATH = `${path.join(home, 'old')}:/usr/bin:/bin`;
    register('gemini', [path.join(home, 'alias', 'astra'), 'mcp', '--allowed-dir', home], env);
    expect(await cmdSetup(out, ['--assistants', 'cursor', '--allowed-dir', home], env, async (q) => (q.startsWith('Remove') ? 'y' : ''), [program])).toBe(0);
    expect(currentCommand('gemini', env)!.join(' ')).not.toContain(path.join(home, 'alias'));
  });

  it('asks a program for its version once, however many names lead to it', () => {
    const file = write(path.join(home, 'old', 'astra'), '#!/bin/sh\necho asked >> "$HOME/asked"\necho "astra 0.5.0"\n');
    write(path.join(home, 'old', 'ooxml-validator'), '#!/bin/sh\n');
    fs.mkdirSync(path.join(home, 'alias'));
    for (const name of ['astra', 'ooxml-validator']) fs.linkSync(path.join(home, 'old', name), path.join(home, 'alias', name));
    env.vars.PATH = `${path.dirname(file)}:${path.join(home, 'alias')}`;
    const saved = process.env.HOME;
    process.env.HOME = home;
    try {
      findCopies(env, [standalone(path.join(home, 'bin'), '0.6.0')], '0.6.0');
    } finally {
      process.env.HOME = saved;
    }
    expect(fs.readFileSync(path.join(home, 'asked'), 'utf8').trim().split('\n')).toEqual(['asked']);
  });

  it('leaves no temporary file when the state cannot be written', () => {
    const file = path.join(home, 'state', 'update.json');
    fs.mkdirSync(file, { recursive: true });
    writeState({ notices: false }, file);
    expect(fs.readdirSync(path.dirname(file))).toEqual(['update.json']);
  });

  it('takes the release address without the spaces around it, also for the installer', () => {
    expect(releaseBase({ ASTRA_DOWNLOAD_BASE: ' https://mirror.example/releases ' })).toBe('https://mirror.example/releases');
    expect(releaseBase({ ASTRA_DOWNLOAD_BASE: '  ' })).toBe('https://github.com/Attentionform/astra/releases');
  });

  it('reads a release only from an address that nothing on the way can change', async () => {
    for (const bad of [' http://evil.example/x', 'HTTP://evil.example/x', 'http://localhost:80@evil.example/x', 'file://server/share/x', 'file:////server/share/x', 'ftp://evil.example/x']) {
      await expect(releaseFile(bad, 1000), bad).rejects.toThrow(/https/);
    }
  });

  it('judges every step of a redirect before it is taken', async () => {
    const asked: string[] = [];
    const answer = (status: number, location?: string) => ({ status, ok: status < 300, headers: new Headers(location ? { location } : {}), text: async () => 'the file' });
    const hops: Record<string, ReturnType<typeof answer>> = {
      'https://good.example/a': answer(302, '/b'),
      'https://good.example/b': answer(200),
      'https://good.example/bad': answer(302, 'http://evil.example/x'),
      'https://good.example/round': answer(302, '/round'),
    };
    vi.stubGlobal('fetch', async (url: URL) => (asked.push(String(url)), hops[String(url)] ?? answer(200)));
    try {
      expect(await releaseFile('https://good.example/a', 1000)).toBe('the file');
      await expect(releaseFile('https://good.example/bad', 1000)).rejects.toThrow(/https/);
      expect(asked).not.toContain('http://evil.example/x');
      await expect(releaseFile('https://good.example/round', 1000)).rejects.toThrow(/redirect/);
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it('says that the release address is the reason, when no version can be read from it', async () => {
    env.vars.ASTRA_DOWNLOAD_BASE = 'http://evil.example';
    env.vars.PATH = '';
    expect(await cmdUpdate(out, ['--yes'], env, null, [standalone(path.join(home, 'bin'), '0.6.0')])).not.toBe(0);
    expect(text()).toContain('nothing was changed: a release is read only over https');
  });
});
