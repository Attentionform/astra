/** Where setup puts the skill, and what a few messages say. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { cmdSetup } from '../../packages/cli/src/cli/setup-cmd';
import type { Env } from '../../packages/cli/src/cli/mcp-register';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { handleNewDocument } from '../../packages/engine/src/tool-layer/tools/new-document';

const out = { json: false, verbose: false } as never;
let home: string;
let env: Env;

beforeEach(() => {
  home = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-places-'));
  env = { home, platform: 'linux', vars: { PATH: '' } };
  for (const dir of ['Documents', '.cursor', '.claude']) fs.mkdirSync(path.join(home, dir), { recursive: true });
  vi.spyOn(console, 'log').mockImplementation(() => {});
  vi.spyOn(console, 'error').mockImplementation(() => {});
});

afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(home, { recursive: true, force: true });
});

const has = (...parts: string[]) => fs.existsSync(path.join(home, ...parts, 'astra', 'SKILL.md'));
const skill = (assistants: string) => cmdSetup(out, ['--assistants', assistants, '--no-mcp'], env, null);

describe('the skill', () => {
  it('goes where a variable moved the settings of an assistant', async () => {
    env.vars.CLAUDE_CONFIG_DIR = path.join(home, 'claude-conf');
    env.vars.COPILOT_HOME = path.join(home, 'copilot-conf');
    expect(await skill('claude,vscode')).toBe(0);
    expect([has('claude-conf', 'skills'), has('copilot-conf', 'skills'), has('.claude', 'skills')]).toEqual([true, true, false]);
  });

  it('stays with Cursor when it cannot see the folder that Claude Code was moved to', async () => {
    env.vars.CLAUDE_CONFIG_DIR = path.join(home, 'claude-conf');
    expect(await skill('cursor')).toBe(0);
    expect(await skill('claude,cursor')).toBe(0);
    expect([has('claude-conf', 'skills'), has('.cursor', 'skills')]).toEqual([true, true]);
  });

  it('is listed once when a variable names the usual folder', async () => {
    env.vars.CLAUDE_CONFIG_DIR = path.join(home, '.claude');
    expect(await skill('claude,cursor')).toBe(0);
    expect([has('.claude', 'skills'), has('.cursor', 'skills')]).toEqual([true, false]);
  });

  it('is listed once, whichever assistant was set up first', async () => {
    expect(await skill('cursor')).toBe(0);
    expect(has('.cursor', 'skills')).toBe(true);
    expect(await skill('claude')).toBe(0);
    expect([has('.cursor', 'skills'), has('.claude', 'skills')]).toEqual([false, true]);
    expect(await skill('cursor')).toBe(0);
    expect(has('.cursor', 'skills')).toBe(false);
  });
});

describe('a template outside the allowed folders', () => {
  it('is named as the template, not as the document', async () => {
    const before = process.env.ASTRA_EXTRA_DOC_ROOTS;
    process.env.ASTRA_EXTRA_DOC_ROOTS = path.join(home, 'Documents');
    try {
      const result = (await handleNewDocument(createMcpSessionStore(), { outPath: path.join(home, 'Documents', 'a.docx'), template: path.join(home, 'x.docx') })) as { message: string };
      expect(result.message).toContain('Template path is outside');
    } finally {
      if (before === undefined) delete process.env.ASTRA_EXTRA_DOC_ROOTS;
      else process.env.ASTRA_EXTRA_DOC_ROOTS = before;
    }
  });
});
