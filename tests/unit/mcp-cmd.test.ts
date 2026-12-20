// The arguments of `astra mcp add | remove | list`.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { cmdMcp } from '../../packages/cli/src/cli/mcp-cmd';
import { isServeRequest } from '../../packages/cli/src/cli/serve-cmd';
import { currentCommand, type Env } from '../../packages/cli/src/cli/mcp-register';

let home: string;
let env: Env;
const out = { json: false, verbose: false } as never;

beforeEach(() => {
  home = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-mcp-cmd-'));
  env = { home, platform: 'linux', vars: { PATH: '' } };
  fs.mkdirSync(path.join(home, '.cursor'));
  vi.spyOn(console, 'log').mockImplementation(() => {});
  vi.spyOn(console, 'error').mockImplementation(() => {});
});

afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(home, { recursive: true, force: true });
});

const folders = () => currentCommand('cursor', env)!.filter((_, i, all) => all[i - 1] === '--allowed-dir');

describe('astra mcp', () => {
  it('is the server unless the next word is add, remove or list', () => {
    expect(isServeRequest(['mcp'])).toBe(true);
    expect(isServeRequest(['mcp', '--allowed-dir', 'x'])).toBe(true);
    for (const sub of ['add', 'remove', 'list']) expect(isServeRequest(['mcp', sub])).toBe(false);
  });

  it('add uses the Documents folder, or the folders that are named', async () => {
    fs.mkdirSync(path.join(home, 'Documents'));
    expect(await cmdMcp(out, ['add', 'all'], env)).toBe(0);
    expect(folders()).toEqual([path.join(home, 'Documents')]);
    const work = path.join(home, 'work');
    fs.mkdirSync(work);
    expect(await cmdMcp(out, ['add', 'cursor', '--allowed-dir', work, `--allowed-dir=${home}`], env)).toBe(0);
    expect(folders()).toEqual([work, home]);
    expect(await cmdMcp(out, ['remove', 'all'], env)).toBe(0);
    expect(currentCommand('cursor', env)).toBeNull();
  });

  it('add needs a folder that is there', async () => {
    expect(await cmdMcp(out, ['add', 'cursor'], env)).toBe(2);
    expect(await cmdMcp(out, ['add', 'cursor', '--allowed-dir', path.join(home, 'none')], env)).toBe(2);
    expect(fs.existsSync(path.join(home, '.cursor', 'mcp.json'))).toBe(false);
  });

  it('refuses no name, an unknown name and an unknown flag', async () => {
    expect(await cmdMcp(out, ['add'], env)).toBe(2);
    expect(await cmdMcp(out, ['add', 'word'], env)).toBe(2);
    expect(await cmdMcp(out, ['remove', '--allowed-dir', home], env)).toBe(2);
    expect(await cmdMcp(out, ['list', 'cursor'], env)).toBe(2);
  });

  it('fails, and changes the others, when one settings file cannot be read', async () => {
    fs.mkdirSync(path.join(home, '.gemini', 'config'), { recursive: true });
    fs.writeFileSync(path.join(home, '.gemini', 'config', 'mcp_config.json'), '{ broken');
    fs.mkdirSync(path.join(home, 'Documents'));
    expect(await cmdMcp(out, ['add', 'antigravity,cursor'], env)).toBe(1);
    expect(currentCommand('cursor', env)).not.toBeNull();
  });
});
