// `astra setup`: what it asks, what it puts in, and that `--remove` takes out only that.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { cmdSetup, type Ask } from '../../packages/cli/src/cli/setup-cmd';
import { currentCommand, register, type Env } from '../../packages/cli/src/cli/mcp-register';
import { skillTargets } from '../../packages/cli/src/cli/skill-cmd';

const doctor = vi.hoisted(() => ({ broken: false }));
vi.mock('../../packages/cli/src/cli/doctor-cmd', () => ({
  doctorChecks: async () => [{ name: 'Word file validator', state: doctor.broken ? 'broken' : 'ok', detail: 'stub', remedy: 'install astra again' }],
  printChecks: () => undefined,
}));

let home: string;
let env: Env;
const out = { json: false, verbose: false } as never;
const has = (...parts: string[]) => fs.existsSync(path.join(home, ...parts));
const answers = (...list: string[]): Ask => async () => list.shift() ?? '';

beforeEach(() => {
  home = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-setup-'));
  env = { home, platform: 'linux', vars: { PATH: '' } };
  for (const dir of ['.cursor', '.gemini/config', 'Documents']) fs.mkdirSync(path.join(home, dir), { recursive: true });
  vi.spyOn(console, 'log').mockImplementation(() => {});
  vi.spyOn(console, 'error').mockImplementation(() => {});
});

afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(home, { recursive: true, force: true });
});

describe('astra setup', () => {
  it('sets up every assistant found, with the Documents folder, when the answers are empty', async () => {
    expect(await cmdSetup(out, [], env, answers('', ''))).toBe(0);
    for (const id of ['antigravity', 'cursor']) expect(currentCommand(id, env)!.slice(-2)).toEqual(['--allowed-dir', path.join(home, 'Documents')]);
    expect(has('.cursor', 'skills', 'astra', 'SKILL.md')).toBe(true);
    expect(has('.gemini', 'config', 'skills', 'astra', 'SKILL.md')).toBe(true);
  });

  it('takes one folder per question until an empty answer, asking again only for the one that is not there', async () => {
    for (const dir of ['work', 'Client Files, Inc', 'last', 'Dragged In']) fs.mkdirSync(path.join(home, dir));
    const asked: string[] = [];
    const given = ['all', '', '~/work', 'nope', `"${path.join(home, 'Client Files, Inc')}"`, ` '${path.join(home, 'last')}' `, '~/work', `${home}/Dragged\\ In `, ''];
    const ask: Ask = async (question) => {
      asked.push(question);
      return given.shift() ?? '';
    };
    expect(await cmdSetup(out, [], env, ask)).toBe(0);
    const folders = ['Documents', 'work', 'Client Files, Inc', 'last', 'Dragged In'].map((dir) => path.join(home, dir));
    expect(currentCommand('cursor', env)!.slice(-10)).toEqual(folders.flatMap((dir) => ['--allowed-dir', dir]));
    expect(asked.filter((q) => q.startsWith('Folder ')).map((q) => q.split(' ')[1])).toEqual(['1', '2', '3', '3', '4', '5', '5', '6']);
    expect(asked[1]).toContain(`[${path.join(home, 'Documents')}]`);
    expect(asked[2]).toContain('(Enter to finish)');
  });

  it('does not take empty quotes for a folder, and goes on asking after several mistakes', async () => {
    fs.mkdirSync(path.join(home, 'work'));
    const given = ['all', '', '""', '"   "', 'a', 'b', 'c', 'd', '~/work', ''];
    const ask: Ask = async () => given.shift() ?? '';
    expect(await cmdSetup(out, [], env, ask)).toBe(0);
    expect(currentCommand('cursor', env)!.slice(-4)).toEqual(['--allowed-dir', path.join(home, 'Documents'), '--allowed-dir', path.join(home, 'work')]);
  });

  it('takes a choice by number and a typed folder, and asks again for one that is not there', async () => {
    fs.mkdirSync(path.join(home, 'work'));
    expect(await cmdSetup(out, [], env, answers('nine', '2', '~/none', '~/work'))).toBe(0);
    expect(currentCommand('cursor', env)!.at(-1)).toBe(path.join(home, 'work'));
    expect(currentCommand('antigravity', env)).toBeNull();
  });

  it('does nothing for none', async () => {
    expect(await cmdSetup(out, [], env, answers('none'))).toBe(0);
    expect(currentCommand('cursor', env)).toBeNull();
    expect(has('.cursor', 'skills')).toBe(false);
  });

  it('with no terminal and no answer given, says how to run it and changes nothing', async () => {
    expect(await cmdSetup(out, [], env, null)).toBe(2);
    expect(currentCommand('cursor', env)).toBeNull();
  });

  it('follows the flags: --yes, one half only, named assistants', async () => {
    expect(await cmdSetup(out, ['--yes', '--no-skill'], env, null)).toBe(0);
    expect(currentCommand('cursor', env)).not.toBeNull();
    expect(has('.cursor', 'skills')).toBe(false);
    expect(await cmdSetup(out, ['--assistants=cursor', '--no-mcp'], env, null)).toBe(0);
    expect(has('.cursor', 'skills', 'astra')).toBe(true);
  });

  it('removes what it put in, and leaves an entry that starts another program and a folder it did not make', async () => {
    await cmdSetup(out, ['--yes'], env, null);
    register('gemini', ['/usr/bin/other-astra', 'mcp'], env);
    fs.mkdirSync(path.join(home, '.gemini', 'skills', 'astra'), { recursive: true });
    fs.writeFileSync(path.join(home, '.gemini', 'skills', 'astra', 'SKILL.md'), 'mine\n');
    expect(await cmdSetup(out, ['--remove'], env, null)).toBe(0);
    expect(currentCommand('cursor', env)).toBeNull();
    expect(has('.cursor', 'skills', 'astra')).toBe(false);
    expect(currentCommand('gemini', env)).not.toBeNull();
    expect(has('.gemini', 'skills', 'astra', 'SKILL.md')).toBe(true);
  });

  it('leaves the entry and the skill of another install of ASTra that runs with the same Node', async () => {
    await cmdSetup(out, ['--assistants', 'cursor', '--yes'], env, null);
    const other = path.join(home, 'elsewhere', 'astra', 'cli.js');
    fs.mkdirSync(path.dirname(other), { recursive: true });
    fs.writeFileSync(other, '');
    register('cursor', [process.execPath, other, 'mcp'], env);
    expect(await cmdSetup(out, ['--remove'], env, null)).toBe(0);
    expect(currentCommand('cursor', env)).not.toBeNull();
    expect(has('.cursor', 'skills', 'astra', 'SKILL.md')).toBe(true);
  });

  it('refuses a temporary npx copy before it installs anything', async () => {
    const script = process.argv[1];
    process.argv[1] = path.join(home, '_npx', 'x', 'cli.js');
    try {
      expect(await cmdSetup(out, ['--yes'], env, null)).not.toBe(0);
    } finally {
      process.argv[1] = script;
    }
    expect(has('.cursor', 'skills')).toBe(false);
  });

  it('keeps the opencode skill in the settings folder that XDG_CONFIG_HOME names', async () => {
    env.vars.XDG_CONFIG_HOME = path.join(home, 'x');
    expect(await cmdSetup(out, ['--assistants', 'opencode'], env, null)).toBe(0);
    expect(has('x', 'opencode', 'skills', 'astra', 'SKILL.md')).toBe(true);
    expect(await cmdSetup(out, ['--remove'], env, null)).toBe(0);
    expect(has('x', 'opencode', 'skills', 'astra')).toBe(false);
  });

  it('writes one copy of the skill for agents that read the same folder', () => {
    expect(skillTargets(['claude', 'cursor', 'vscode'])).toEqual(['claude', 'vscode']);
    expect(skillTargets(['codex', 'cursor', 'vscode'])).toEqual(['codex']);
    expect(skillTargets(['cursor', 'vscode'])).toEqual(['cursor', 'vscode']);
  });
});

describe('astra setup run again (an upgrade)', () => {
  const folders = (id: string) => currentCommand(id, env)!.slice(currentCommand(id, env)!.indexOf('--allowed-dir'));

  it('keeps the folders and the added fields of each entry', async () => {
    fs.mkdirSync(path.join(home, 'project'));
    expect(await cmdSetup(out, ['--assistants', 'cursor', '--allowed-dir', path.join(home, 'project')], env, null)).toBe(0);
    const file = path.join(home, '.cursor', 'mcp.json');
    const settings = JSON.parse(fs.readFileSync(file, 'utf8'));
    settings.mcpServers.astra.env = { ASTRA_AUTHOR: 'Legal' };
    fs.writeFileSync(file, JSON.stringify(settings));
    expect(await cmdSetup(out, ['--yes'], env, null)).toBe(0);
    expect(folders('cursor')).toEqual(['--allowed-dir', path.join(home, 'project')]);
    expect(JSON.parse(fs.readFileSync(file, 'utf8')).mcpServers.astra.env).toEqual({ ASTRA_AUTHOR: 'Legal' });
    // The one found now for the first time gets the default folder.
    expect(folders('antigravity')).toEqual(['--allowed-dir', path.join(home, 'Documents')]);
  });

  it('asks no folder when every assistant has one', async () => {
    expect(await cmdSetup(out, ['--yes'], env, null)).toBe(0);
    const asked: string[] = [];
    expect(await cmdSetup(out, [], env, async (question) => { asked.push(question); return ''; })).toBe(0);
    expect(asked.filter((q) => /Folder/.test(q))).toEqual([]);
  });

  it('adds no folder to an entry a person made without one', async () => {
    const file = path.join(home, '.cursor', 'mcp.json');
    expect(await cmdSetup(out, ['--assistants', 'cursor', '--allowed-dir', path.join(home, 'Documents')], env, null)).toBe(0);
    const settings = JSON.parse(fs.readFileSync(file, 'utf8'));
    settings.mcpServers.astra.args = settings.mcpServers.astra.args.slice(0, settings.mcpServers.astra.args.indexOf('--allowed-dir'));
    fs.writeFileSync(file, JSON.stringify(settings));
    expect(await cmdSetup(out, ['--assistants', 'cursor'], env, null)).toBe(0);
    expect(currentCommand('cursor', env)).not.toContain('--allowed-dir');
  });

  it('never writes over the first backup', async () => {
    const file = path.join(home, '.cursor', 'mcp.json');
    fs.writeFileSync(file, '{"mcpServers":{"other":{"command":"x"}}}');
    for (const dir of ['Documents', '.cursor', '.gemini']) register('cursor', ['astra', 'mcp', '--allowed-dir', path.join(home, dir)], env);
    expect(fs.readFileSync(`${file}.astra-backup`, 'utf8')).toBe('{"mcpServers":{"other":{"command":"x"}}}');
    expect(fs.existsSync(`${file}.astra-backup-last`)).toBe(true);
  });
});

describe('astra setup on a machine where ASTra cannot work', () => {
  it('fails, says what is broken, and does not say to restart', async () => {
    doctor.broken = true;
    const said: string[] = [];
    vi.mocked(console.log).mockImplementation((m?: unknown) => void said.push(String(m)));
    try {
      expect(await cmdSetup(out, ['--yes'], env, null)).toBe(1);
      expect(said.join('\n')).not.toContain('Restart the assistants');
      said.length = 0;
      expect(await cmdSetup({ json: true, verbose: false } as never, ['--yes'], env, null)).toBe(1);
      expect(JSON.parse(said.join('\n'))).toMatchObject({ ok: false, code: 'E_DEPENDENCY', remedy: 'install astra again' });
    } finally {
      doctor.broken = false;
    }
  });
});

describe('a Claude entry that can be neither added nor put back', () => {
  it('is reported as gone, with the backup, not as unchanged', async () => {
    const bin = path.join(home, 'bin');
    fs.mkdirSync(bin);
    fs.writeFileSync(path.join(bin, 'claude'), '#!/bin/sh\ncase "$*" in *" add "*) exit 1;; esac\n', { mode: 0o755 });
    env = { home, platform: 'linux', vars: { PATH: bin } };
    fs.writeFileSync(path.join(home, '.claude.json'), JSON.stringify({ mcpServers: { astra: { command: 'old-astra', args: ['mcp'] } } }));
    const said: string[] = [];
    vi.mocked(console.log).mockImplementation((m?: unknown) => void said.push(String(m)));
    expect(await cmdSetup(out, ['--assistants', 'claude', '--no-skill'], env, null)).toBe(1);
    const line = said.join('\n');
    expect(line).not.toContain('not changed');
    expect(line).toContain('.astra-backup');
  });
});

describe('astra setup when one assistant cannot be set up', () => {
  it('claims no folders for it', async () => {
    fs.writeFileSync(path.join(home, '.cursor', 'mcp.json'), 'not json');
    const said: string[] = [];
    vi.mocked(console.log).mockImplementation((m?: unknown) => void said.push(String(m)));
    expect(await cmdSetup(out, ['--yes', '--no-skill'], env, null)).toBe(1);
    expect(said.join('\n')).not.toMatch(/Cursor may read/);
    expect(said.join('\n')).toMatch(/Antigravity may read/);
  });
});
