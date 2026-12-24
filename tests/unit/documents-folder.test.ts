/** The Documents folder that `astra setup` and `astra mcp add` suggest and give: the one the system names, which OneDrive moves. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { cmdSetup } from '../../packages/cli/src/cli/setup-cmd';
import { cmdMcp } from '../../packages/cli/src/cli/mcp-cmd';
import { currentCommand, currentEnv, documentsFolder, type Env } from '../../packages/cli/src/cli/mcp-register';

const out = { json: false, verbose: false } as never;
let home: string;
let moved: string;
let env: Env;

beforeEach(() => {
  home = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-documents-'));
  moved = path.join(home, 'OneDrive', 'Documents');
  env = { home, platform: 'linux', vars: { PATH: '' }, documents: () => moved };
  for (const dir of [path.join(home, '.cursor'), path.join(home, 'Documents'), moved]) fs.mkdirSync(dir, { recursive: true });
  vi.spyOn(console, 'log').mockImplementation(() => {});
  vi.spyOn(console, 'error').mockImplementation(() => {});
});

afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(home, { recursive: true, force: true });
});

const given = () => currentCommand('cursor', env)!.slice(-2);

describe('a Documents folder that was moved', () => {
  it('is what setup suggests and gives', async () => {
    const asked: string[] = [];
    expect(await cmdSetup(out, [], env, async (question) => (asked.push(question), ''))).toBe(0);
    expect(asked.join('\n')).toContain(`[${moved}]`);
    expect(given()).toEqual(['--allowed-dir', moved]);
  });

  it('is what setup gives without questions', async () => {
    expect(await cmdSetup(out, ['--yes'], env, null)).toBe(0);
    expect(given()).toEqual(['--allowed-dir', moved]);
  });

  it('is what mcp add gives when no folder is named', async () => {
    expect(await cmdMcp(out, ['add', 'cursor'], env)).toBe(0);
    expect(given()).toEqual(['--allowed-dir', moved]);
  });

  it('is the usual one when the system names none', () => {
    expect(documentsFolder({ ...env, documents: () => null })).toBe(path.join(home, 'Documents'));
    expect(documentsFolder({ home, platform: 'linux', vars: {} })).toBe(path.join(home, 'Documents'));
  });

  it('is not asked of the system when HOME is set to another place', () => {
    const before = [process.env.HOME, process.env.USERPROFILE];
    process.env.HOME = process.env.USERPROFILE = home;
    try {
      expect(documentsFolder(currentEnv())).toBe(path.join(home, 'Documents'));
    } finally {
      [process.env.HOME, process.env.USERPROFILE] = before;
    }
  });

  it.runIf(process.platform === 'win32')('is asked of Windows, which names a folder that is there', () => {
    const found = currentEnv().documents?.();
    expect(found).toBeTruthy();
    expect(path.isAbsolute(found!) && fs.statSync(found!).isDirectory()).toBe(true);
  });
});
