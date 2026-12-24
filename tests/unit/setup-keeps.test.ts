/** Running setup again, as every upgrade does, keeps what a person set, and a folder that is gone does not take the server away. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { spawnSync } from 'child_process';
import { parse } from 'jsonc-parser';
import { cmdSetup } from '../../packages/cli/src/cli/setup-cmd';
import { keepCodexSettings } from '../../packages/cli/src/cli/entry-kept';
import { assistantChecks } from '../../packages/cli/src/cli/entries';
import { ASSISTANTS, currentCommand, register, type Env } from '../../packages/cli/src/cli/mcp-register';
import { getMcpAllowedRoots } from '../../packages/engine/src/tool-layer/lib/session-store';

const out = { json: false, verbose: false } as never;
let home: string;
let env: Env;
let printed: string[];

beforeEach(() => {
  home = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-keeps-'));
  env = { home, platform: 'linux', vars: { PATH: path.join(home, 'bin') } };
  for (const dir of ['bin', '.cursor', 'Documents']) fs.mkdirSync(path.join(home, dir), { recursive: true });
  printed = [];
  vi.spyOn(console, 'log').mockImplementation((...line) => void printed.push(line.join(' ')));
  vi.spyOn(console, 'error').mockImplementation((...line) => void printed.push(line.join(' ')));
});

afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(home, { recursive: true, force: true });
});

const write = (file: string, text: string) => {
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, text);
};
const read = (file: string) => fs.readFileSync(file, 'utf8');
const setup = (...args: string[]) => cmdSetup(out, [...args, '--no-skill', '--yes'], env, null);

describe('a second setup', () => {
  const flags = ['--strict-validation', '--office-version', 'Office2016', '--open-validation-timeout=5000'];

  it('keeps the server flags of an entry, with the folders it has or with new ones', async () => {
    const work = path.join(home, 'work');
    fs.mkdirSync(work);
    register('cursor', ['old-astra', 'mcp', '--allowed-dir', work, ...flags], env);
    expect(await setup('--assistants', 'cursor')).toBe(0);
    expect(currentCommand('cursor', env)!.join(' ')).toContain(`mcp ${flags.join(' ')} --allowed-dir ${work}`);
    expect(await setup('--assistants', 'cursor', '--allowed-dir', path.join(home, 'Documents'))).toBe(0);
    const now = currentCommand('cursor', env)!;
    expect(now.join(' ')).toContain(`mcp ${flags.join(' ')} --allowed-dir ${path.join(home, 'Documents')}`);
    expect(now.filter((part) => part === '--strict-validation')).toHaveLength(1);
    expect(now).not.toContain(work);
  });

  it('keeps the tools that a person left in the VS Code entry', async () => {
    const file = ASSISTANTS.vscode.file(env);
    write(file, JSON.stringify({ mcpServers: { astra: { type: 'stdio', command: 'old', args: ['mcp'], tools: ['inspect_document'], timeout: 5 } } }));
    expect(await setup('--assistants', 'vscode')).toBe(0);
    expect(parse(read(file)).mcpServers.astra).toMatchObject({ tools: ['inspect_document'], timeout: 5 });
  });

  it('keeps the fields of a Claude Code entry', () => {
    write(path.join(home, 'bin', 'claude'), `#!${process.execPath}
const fs = require('fs'); const file = ${JSON.stringify(path.join(home, '.claude.json'))};
const data = JSON.parse(fs.readFileSync(file, 'utf8')); const [, verb, , , , ...rest] = process.argv.slice(2);
if (process.argv[3] === 'remove') delete data.mcpServers.astra;
else { const words = process.argv.slice(process.argv.indexOf('--') + 1); data.mcpServers.astra = { type: 'stdio', command: words[0], args: words.slice(1), env: {} }; }
fs.writeFileSync(file, JSON.stringify(data));
`);
    fs.chmodSync(path.join(home, 'bin', 'claude'), 0o755);
    write(path.join(home, '.claude.json'), JSON.stringify({ other: 1, mcpServers: { astra: { type: 'stdio', command: 'old', args: ['mcp'], timeout: 7, alwaysLoad: true } } }));
    register('claude', ['new', 'mcp'], env);
    const data = JSON.parse(read(path.join(home, '.claude.json')));
    expect(data.other).toBe(1);
    expect(data.mcpServers.astra).toMatchObject({ command: 'new', args: ['mcp'], timeout: 7, alwaysLoad: true });
  });

  it('keeps the fields and tool settings of a Codex entry', () => {
    const file = path.join(home, '.codex', 'config.toml');
    // As `codex mcp add` does: the tables of the entry are written anew, with the command, the arguments and the variables only.
    write(path.join(home, 'bin', 'codex'), `#!${process.execPath}
const fs = require('fs'); const file = ${JSON.stringify(file)}; const argv = process.argv.slice(2);
let text = fs.readFileSync(file, 'utf8');
if (argv[1] === 'get') { const at = /\\[mcp_servers\\.astra\\]\\ncommand = "([^"]*)"\\nargs = (\\[.*\\])/.exec(text); process.stdout.write(JSON.stringify({ transport: at ? { command: at[1], args: JSON.parse(at[2]) } : {} })); process.exit(0); }
const words = argv.slice(argv.indexOf('--') + 1);
const rest = text.split(/^(?=\\[)/m).filter((block) => !block.startsWith('[mcp_servers.astra')).join('');
fs.writeFileSync(file, rest + '[mcp_servers.astra]\\ncommand = ' + JSON.stringify(words[0]) + '\\nargs = ' + JSON.stringify(words.slice(1)) + '\\n');
`);
    fs.chmodSync(path.join(home, 'bin', 'codex'), 0o755);
    write(
      file,
      `model = "x"\n\n[mcp_servers.astra]\ncommand = "old"\nargs = ["mcp"]\nenabled = false\n# blocked on purpose\ndisabled_tools = [\n  "sanitize_document",\n  "revert_document",\n]\nstartup_timeout_sec = 40\n\n[mcp_servers.astra.tools.save_document]\napproval_mode = "approve"\n\n[mcp_servers.other]\ncommand = "o"\n`
    );
    register('codex', ['new', 'mcp'], env);
    const after = read(file);
    expect(after).toContain('command = "new"');
    expect(after).not.toContain('"old"');
    for (const kept of ['model = "x"', 'enabled = false', '# blocked on purpose', '"revert_document",\n]', 'startup_timeout_sec = 40', '[mcp_servers.astra.tools.save_document]\napproval_mode = "approve"', '[mcp_servers.other]\ncommand = "o"']) {
      expect(after, kept).toContain(kept);
    }
    expect(after.match(/^command = "new"$/gm)).toHaveLength(1);
  });
});

describe('a Codex entry in another spelling', () => {
  const after = '[mcp_servers.astra]\ncommand = "new"\nargs = ["mcp"]\n';
  const said = { enabled: false, enabled_tools: null, disabled_tools: ['a'], startup_timeout_sec: 40, tool_timeout_sec: null, transport: { cwd: null, env_vars: [] } };
  const same = 'enabled = false\ndisabled_tools = ["a"]\nstartup_timeout_sec = 40\n';

  it.each([
    ['an indented table', `  [mcp_servers.astra]\n  command = "old"\n${same.replace(/^(?=.)/gm, '  ')}`],
    ['a quoted name and Windows line ends', `[mcp_servers."astra"]\ncommand = "old"\n${same}`.replace(/\n/g, '\r\n')],
    ['a list with a bracket on a line of its own', `[mcp_servers.astra]\nargs = [\n["mcp"]\n]\n${same}`],
    ['dotted keys', '[mcp_servers]\nastra.command = "old"\nastra.enabled = false\n'],
  ])('%s', (_name, before) => {
    const text = keepCodexSettings(before, after, said);
    for (const kept of ['enabled = false', 'disabled_tools = ["a"]', 'startup_timeout_sec = 40', 'command = "new"']) expect(text).toContain(kept);
    expect(text).not.toContain('old');
    expect(text.match(/^\s*enabled =/gm)).toHaveLength(1);
  });

  it('one line', () => {
    const text = keepCodexSettings('[mcp_servers]\nastra = { command = "old", enabled = false }\n', '[mcp_servers]\nastra = { command = "new", args = ["mcp"]}\n', said);
    expect(text).toBe('[mcp_servers]\nastra = { command = "new", args = ["mcp"], enabled = false, disabled_tools = ["a"], startup_timeout_sec = 40 }\n');
  });
});

describe('a folder that is gone', () => {
  const gone = () => path.join(home, 'gone');

  it('is said by setup and by doctor, and stays in the entry', async () => {
    register('cursor', ['astra', 'mcp', '--allowed-dir', path.join(home, 'Documents'), '--allowed-dir', gone()], env);
    expect(await setup('--assistants', 'cursor')).toBe(0);
    expect(printed.join('\n')).toContain(`the folder ${gone()} is not there`);
    expect(currentCommand('cursor', env)).toContain(gone());
    expect(assistantChecks(env).find((check) => check.name.startsWith('Cursor'))).toMatchObject({ state: 'missing', detail: expect.stringContaining(gone()) });
  });

  it('does not stop `astra mcp`', () => {
    const run = spawnSync(process.execPath, [path.resolve('packages/cli/dist/cli.js'), 'mcp', '--allowed-dir', path.join(home, 'Documents'), '--allowed-dir', gone()], { input: '', encoding: 'utf8', timeout: 30_000 });
    expect(run.status, run.stderr).toBe(0);
    expect(run.stderr).toContain('not there');
  });

  it('never opens the usual folders in its place', () => {
    const before = process.env.ASTRA_EXTRA_DOC_ROOTS;
    process.env.ASTRA_EXTRA_DOC_ROOTS = gone();
    try {
      expect(getMcpAllowedRoots()).toEqual([]);
    } finally {
      if (before === undefined) delete process.env.ASTRA_EXTRA_DOC_ROOTS;
      else process.env.ASTRA_EXTRA_DOC_ROOTS = before;
    }
  });
});
