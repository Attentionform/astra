// The entries that assistants hold: one whose program is gone, one of another copy, an old skill, and the Node path that is written.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { cmdSetup } from '../../packages/cli/src/cli/setup-cmd';
import { currentCommand, register, type Env } from '../../packages/cli/src/cli/mcp-register';
import { assistantChecks } from '../../packages/cli/src/cli/entries';

vi.mock('../../packages/cli/src/cli/doctor-cmd', () => ({ doctorChecks: async () => [], printChecks: () => undefined }));

let home: string;
let env: Env;
let said: string[];
const out = { json: false, verbose: false } as never;
const gone = (h: string): string[] => [path.join(h, 'old-node', 'bin', 'node'), path.join(h, 'old-node', 'lib', 'node_modules', '@attentionform', 'astra', 'dist', 'cli.js'), 'mcp'];

beforeEach(() => {
  home = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-entries-'));
  env = { home, platform: 'linux', vars: { PATH: '' } };
  for (const dir of ['.cursor', 'Documents']) fs.mkdirSync(path.join(home, dir), { recursive: true });
  said = [];
  vi.spyOn(console, 'log').mockImplementation((line: string) => void said.push(String(line)));
  vi.spyOn(console, 'error').mockImplementation((line: string) => void said.push(String(line)));
  vi.spyOn(process.stdout, 'write').mockImplementation((chunk: unknown) => (said.push(String(chunk)), true));
});

afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(home, { recursive: true, force: true });
});

describe('astra setup and entries that changed', () => {
  it('removes its own entry whose program is gone, as after a Node.js upgrade', async () => {
    register('cursor', gone(home), env);
    expect(await cmdSetup(out, ['--remove'], env, null)).toBe(0);
    expect(currentCommand('cursor', env)).toBeNull();
  });

  it('knows a dead entry that names the link npm puts in bin, and one whose Node is still there', async () => {
    const link = path.join(home, 'old-node', 'bin', 'astra');
    register('cursor', [path.join(home, 'old-node', 'bin', 'node'), link, 'mcp'], env);
    expect(await cmdSetup(out, ['--remove'], env, null)).toBe(0);
    expect(currentCommand('cursor', env)).toBeNull();
    register('cursor', [process.execPath, link, 'mcp'], env);
    expect(assistantChecks(env)[0].detail).toContain(`${link}, which is not there`);
  });

  it('says which entry it left, instead of that there is nothing to remove', async () => {
    const other = path.join(home, 'other', 'node_modules', '@attentionform', 'astra', 'dist', 'cli.js');
    fs.mkdirSync(path.dirname(other), { recursive: true });
    fs.writeFileSync(other, '');
    register('cursor', [process.execPath, other, 'mcp'], env);
    expect(await cmdSetup(out, ['--remove'], env, null)).toBe(0);
    expect(currentCommand('cursor', env)).not.toBeNull();
    expect(said.join('\n')).toContain(other);
    expect(said.join('\n')).not.toContain('Nothing to remove');
  });

  it('writes the Node path that survives an upgrade: the one on PATH when it is this Node', async () => {
    const bin = path.join(home, 'bin');
    fs.mkdirSync(bin);
    fs.symlinkSync(process.execPath, path.join(bin, 'node'));
    env.vars.PATH = bin;
    expect(await cmdSetup(out, ['--assistants', 'cursor', '--yes'], env, null)).toBe(0);
    expect(currentCommand('cursor', env)![0]).toBe(path.join(bin, 'node'));
  });
});

describe.skipIf(process.platform === 'win32')('a Codex that is installed and was never used', () => {
  beforeEach(() => {
    fs.mkdirSync(path.join(home, 'bin'));
    fs.writeFileSync(path.join(home, 'bin', 'codex'), '#!/bin/sh\necho "cannot start" >&2\nexit 1\n', { mode: 0o755 });
    env.vars.PATH = path.join(home, 'bin');
  });

  it('has no entry: it is not run, and neither remove nor doctor fails on it', async () => {
    expect(await cmdSetup(out, ['--remove'], env, null)).toBe(0);
    expect(assistantChecks(env)).toEqual([]);
  });
});

describe('doctor on assistants', () => {
  it('reports an entry that points at a missing program', () => {
    register('cursor', gone(home), env);
    const check = assistantChecks(env).find((c) => c.name.includes('Cursor'))!;
    expect(check.state).toBe('missing');
    expect(check.detail).toContain('old-node');
    expect(check.remedy).toContain('astra setup');
  });

  it('reports a skill from another version', async () => {
    await cmdSetup(out, ['--assistants', 'cursor', '--yes'], env, null);
    const file = path.join(home, '.cursor', 'skills', 'astra', 'SKILL.md');
    fs.writeFileSync(file, fs.readFileSync(file, 'utf8').replace(/astra-version: "[^"]*"/, 'astra-version: "0.1.0"'));
    const checks = assistantChecks(env);
    expect(checks.map((c) => `${c.state} ${c.detail}`).join('\n')).toMatch(/missing .*0\.1\.0/);
  });

  it('says nothing about an assistant that was never set up', () => {
    expect(assistantChecks(env)).toEqual([]);
  });
});
