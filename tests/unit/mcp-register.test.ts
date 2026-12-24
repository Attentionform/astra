// `astra mcp add | remove` changes only the `astra` entry of an assistant's settings, keeps everything else, and refuses a file it cannot read.
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { parse } from 'jsonc-parser';
import { ASSISTANTS, currentCommand, isDetected, register, unregister, type Env } from '../../packages/cli/src/cli/mcp-register';

let home: string;
let env: Env;
const command = ['/opt/astra tools/astra', 'mcp', '--allowed-dir', '/home/me/My Documents'];
const json = Object.keys(ASSISTANTS).filter((id) => ASSISTANTS[id].kind === 'json');

beforeEach(() => {
  home = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-mcp-add-'));
  env = { home, platform: 'linux', vars: { PATH: path.join(home, 'bin') } };
});

afterEach(() => fs.rmSync(home, { recursive: true, force: true }));

const fileOf = (id: string) => ASSISTANTS[id].file(env);
const write = (file: string, text: string, mode = 0o644) => {
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, text, { mode });
  fs.chmodSync(file, mode);
};

describe.each(json)('%s settings', (id) => {
  it('are made when there are none, read back, unchanged the second time, and emptied of the entry by remove', () => {
    expect(register(id, command, env)).toMatchObject({ action: 'added' });
    expect(currentCommand(id, env)).toEqual(command);
    expect(register(id, command, env)).toEqual({ file: fileOf(id), action: 'unchanged' });
    expect(unregister(id, env)).toMatchObject({ action: 'removed', previous: command });
    expect(currentCommand(id, env)).toBeNull();
    expect(unregister(id, env)).toEqual({ file: fileOf(id), action: 'absent' });
  });

  it('keep comments, other servers, other settings, permissions, and a copy of what was there', () => {
    const at = (ASSISTANTS[id] as { at: string[] }).at;
    const listed = at.reduceRight((inner, part) => `{ "${part}": ${inner} }`, '{ "other": { "command": "other-server" } }').slice(1, -1).trim();
    const before = `{\n  // my note\n  "theme": "dark",\n  ${listed},\n}\n`;
    write(fileOf(id), before, 0o600);
    const change = register(id, command, env);
    const after = fs.readFileSync(fileOf(id), 'utf8');
    for (const kept of ['// my note', '"theme": "dark"']) expect(after).toContain(kept);
    const servers = () => at.reduce((node, part) => (node as Record<string, unknown>)[part], parse(fs.readFileSync(fileOf(id), 'utf8')) as unknown) as Record<string, unknown>;
    expect(servers().other).toEqual({ command: 'other-server' });
    expect(Object.keys(servers()).sort()).toEqual(['astra', 'other']);
    expect(fs.statSync(fileOf(id)).mode & 0o777).toBe(0o600);
    expect(fs.readFileSync(change.backup!, 'utf8')).toBe(before);
    expect(fs.statSync(change.backup!).mode & 0o777).toBe(0o600);
    unregister(id, env);
    expect(servers()).toEqual({ other: { command: 'other-server' } });
  });

  it('are left as they are when they do not parse', () => {
    write(fileOf(id), '{ "half": ');
    expect(() => register(id, command, env)).toThrow(/not valid JSON/);
    expect(fs.readFileSync(fileOf(id), 'utf8')).toBe('{ "half": ');
  });

  it('say what the entry was before when it is replaced', () => {
    register(id, ['old-astra', 'mcp'], env);
    expect(register(id, command, env)).toMatchObject({ action: 'updated', previous: ['old-astra', 'mcp'] });
  });
});

describe('opencode', () => {
  const read = () => (parse(fs.readFileSync(fileOf('opencode'), 'utf8')) as { mcp: Record<string, unknown> }).mcp;

  it('gets the server under mcp.servers, where opencode 2 looks', () => {
    register('opencode', command, env);
    expect(read()).toEqual({ servers: { astra: { type: 'local', command } } });
  });

  it('has an entry in the older place moved, not doubled, and removed from either', () => {
    write(fileOf('opencode'), JSON.stringify({ mcp: { astra: { type: 'local', command: ['old'] }, other: { type: 'local' } } }));
    expect(register('opencode', command, env)).toMatchObject({ action: 'updated', previous: ['old'] });
    expect(read()).toEqual({ other: { type: 'local' }, servers: { astra: { type: 'local', command } } });
    write(fileOf('opencode'), JSON.stringify({ mcp: { astra: { type: 'local', command } } }));
    expect(register('opencode', command, env)).toMatchObject({ action: 'updated' });
    expect(unregister('opencode', env)).toMatchObject({ action: 'removed' });
    expect(currentCommand('opencode', env)).toBeNull();
  });
});

describe('settings kept elsewhere', () => {
  it('stay a link when the settings file is one', () => {
    const real = path.join(home, 'dotfiles', 'mcp.json');
    write(real, '{}\n');
    fs.mkdirSync(path.join(home, '.cursor'));
    fs.symlinkSync(real, fileOf('cursor'));
    register('cursor', command, env);
    expect(fs.lstatSync(fileOf('cursor')).isSymbolicLink()).toBe(true);
    expect(fs.readFileSync(real, 'utf8')).toContain('"astra"');
  });

  it('are found where each system keeps them', () => {
    expect(ASSISTANTS.vscode.file({ home: '/u', platform: 'darwin', vars: {} })).toBe(path.join('/u', '.copilot', 'mcp-config.json'));
    expect(ASSISTANTS.vscode.file({ home: '/u', platform: 'win32', vars: { COPILOT_HOME: '/c' } })).toBe(path.join('/c', 'mcp-config.json'));
    expect(ASSISTANTS.opencode.file({ home, platform: 'linux', vars: { XDG_CONFIG_HOME: path.join(home, 'x') } })).toBe(path.join(home, 'x', 'opencode', 'opencode.json'));
  });

  it('give VS Code the entry its Copilot agent reads, with all tools on', () => {
    register('vscode', command, env);
    expect(parse(fs.readFileSync(fileOf('vscode'), 'utf8'))).toEqual({ mcpServers: { astra: { type: 'stdio', command: command[0], args: command.slice(1), tools: ['*'] } } });
  });

  it('are changed only for an assistant that is there when asked for all of them', () => {
    expect(Object.keys(ASSISTANTS).filter((id) => isDetected(id, env))).toEqual([]);
    fs.mkdirSync(path.join(home, '.cursor'));
    expect(Object.keys(ASSISTANTS).filter((id) => isDetected(id, env))).toEqual(['cursor']);
  });
});

describe.skipIf(process.platform === 'win32')('assistants that keep their own settings', () => {
  // A stand-in for `claude` and `codex` that records what it is asked.
  function fake(name: string, status = 0) {
    const log = path.join(home, `${name}.log`);
    write(path.join(home, 'bin', name), `#!/bin/sh\nprintf '%s|' "$@" >> "${log}"\necho >> "${log}"\nexit ${status}\n`, 0o755);
    return () => fs.readFileSync(log, 'utf8').trim().split('\n');
  }

  it('claude is asked to remove the old entry and add the new one, each word kept whole', () => {
    const calls = fake('claude');
    expect(register('claude', command, env)).toMatchObject({ action: 'added' });
    expect(calls()).toEqual(['mcp|remove|--scope|user|astra|', `mcp|add|--scope|user|astra|--|${command.join('|')}|`]);
  });

  it('claude is given variables after the name: its -e takes every word up to the next option', () => {
    const log = path.join(home, 'claude.log');
    // Reads the words as Claude Code does: after -e, each word up to the next option or -- is a variable and must hold "=".
    write(
      path.join(home, 'bin', 'claude'),
      `#!/bin/sh\nprintf '%s|' "$@" >> "${log}"\necho >> "${log}"\nenv=0\nfor word in "$@"; do\n  case "$word" in\n    -e) env=1; continue;;\n    -*) env=0; [ "$word" = "--" ] && break; continue;;\n  esac\n  if [ $env = 1 ]; then case "$word" in *=*) ;; *) echo "Invalid environment variable format: $word" >&2; exit 1;; esac; fi\ndone\n`,
      0o755
    );
    write(path.join(home, '.claude.json'), JSON.stringify({ mcpServers: { astra: { command: 'old-astra', args: ['mcp'], env: { ASTRA_DEBUG: '1', B: '2' } } } }));
    expect(register('claude', command, env)).toMatchObject({ action: 'updated' });
    expect(fs.readFileSync(log, 'utf8').trim().split('\n').at(-1)).toBe(`mcp|add|--scope|user|astra|-e|ASTRA_DEBUG=1|-e|B=2|--|${command.join('|')}|`);
  });

  it('claude gets the old entry back when adding the new one fails', () => {
    const log = path.join(home, 'claude.log');
    // Fails to add the new command, and takes the old one.
    write(path.join(home, 'bin', 'claude'), `#!/bin/sh\nprintf '%s|' "$@" >> "${log}"\necho >> "${log}"\ncase "$*" in *"/opt/astra"*) exit 1;; esac\n`, 0o755);
    write(path.join(home, '.claude.json'), JSON.stringify({ mcpServers: { astra: { command: 'old-astra', args: ['mcp'] } } }));
    expect(() => register('claude', command, env)).toThrow(/claude mcp add/);
    expect(fs.readFileSync(log, 'utf8').trim().split('\n').at(-1)).toBe('mcp|add|--scope|user|astra|--|old-astra|mcp|');
  });

  it('does not take a file that cannot run for the program', () => {
    write(path.join(home, 'bin', 'claude'), 'text\n', 0o644);
    expect(isDetected('claude', env)).toBe(false);
  });

  it('reports a command that fails', () => {
    fake('codex', 1);
    expect(() => register('codex', command, env)).toThrow(/codex mcp (get|add)/);
  });

  it('says so when the program is not there', () => {
    expect(() => register('claude', command, env)).toThrow(/not found/);
  });
});
