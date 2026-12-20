/** `astra mcp add | remove | list`: puts the ASTra MCP server into the settings of the AI assistants on this computer. `astra mcp` alone is the server. */
import * as fs from 'fs';
import * as path from 'path';
import { CLI_NAME, CLI_VERSION, EXIT_OK, type GlobalOpts, print, printJson } from './output';
import { failWithCode } from './errors';
import { hasHelpFlag, printCommandHelp, usage } from './usage';
import { selfCommand } from './self-command';
import { ASSISTANTS, currentCommand, currentEnv, isDetected, register, unregister, type Change, type Env } from './mcp-register';

export const MCP_SUBCOMMANDS = ['add', 'remove', 'list'];

const IDS = () => Object.keys(ASSISTANTS);

type Result = { assistant: string } & (Change | { error: string; remedy: string });

const failure = (assistant: string, err: unknown): Result => ({
  assistant,
  error: err instanceof Error ? err.message : String(err),
  remedy: (err as { remedy?: string }).remedy ?? 'check that the settings file can be read and written',
});

/** The folders the server may read and write: those given, else the Documents folder. */
function folders(given: string[], env: Env): string[] | string {
  if (given.length === 0) {
    const documents = path.join(env.home, 'Documents');
    if (!fs.existsSync(documents)) return 'mcp add: say which folder the assistant may read and write with --allowed-dir <dir> (there is no Documents folder to use)';
    return [documents];
  }
  const resolved = given.map((dir) => path.resolve(dir));
  const missing = resolved.find((dir) => !fs.existsSync(dir) || !fs.statSync(dir).isDirectory());
  return missing === undefined ? resolved : `mcp add: --allowed-dir "${missing}" is not a folder`;
}

export async function cmdMcp(out: GlobalOpts, args: string[], env: Env = currentEnv()): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'mcp');
  const [sub, ...rest] = args;

  if (sub === 'list') {
    if (rest.length > 0) return usage(out, `mcp list: unknown argument "${rest[0]}"`);
    const rows = IDS().map((id) => {
      const assistant = ASSISTANTS[id];
      const row = { assistant: id, label: assistant.label, file: assistant.file(env), detected: isDetected(id, env) };
      try {
        return { ...row, command: currentCommand(id, env) };
      } catch (err: unknown) {
        return { ...row, command: null, error: failure(id, err) };
      }
    });
    for (const r of rows) {
      const state = r.command ? `added: ${r.command.join(' ')}` : 'error' in r ? 'settings file cannot be read' : r.detected ? 'not added' : 'not found on this computer';
      print(out, `${r.assistant.padEnd(12)} ${r.label.padEnd(13)} ${state}\n${' '.repeat(27)}${r.file}`);
    }
    printJson(out, { ok: true, command: 'mcp', version: CLI_VERSION, assistants: rows });
    return EXIT_OK;
  }
  if (sub !== 'add' && sub !== 'remove') return usage(out, 'mcp needs a subcommand (add, remove or list), or only --allowed-dir to run the server');

  const names: string[] = [];
  const given: string[] = [];
  for (let i = 0; i < rest.length; i++) {
    const a = rest[i];
    if (sub === 'add' && (a === '--allowed-dir' || a.startsWith('--allowed-dir='))) {
      const value = a === '--allowed-dir' ? rest[++i] : a.slice('--allowed-dir='.length);
      if (!value) return usage(out, 'mcp add: --allowed-dir needs a folder');
      given.push(value);
    } else if (a.startsWith('-')) return usage(out, `mcp ${sub}: unknown argument "${a}"`);
    else names.push(...a.split(',').map((s) => s.trim()).filter(Boolean));
  }
  if (names.length === 0) return usage(out, `mcp ${sub} needs an assistant: ${IDS().join(', ')} or all. \`${CLI_NAME} mcp list\` shows which are on this computer.`);
  const unknown = names.find((name) => name !== 'all' && !(name in ASSISTANTS));
  if (unknown !== undefined) return usage(out, `mcp ${sub}: unknown assistant "${unknown}". The assistants are: ${IDS().join(', ')}, all`);
  const ids = [...new Set(names.flatMap((name) => (name === 'all' ? IDS().filter((id) => isDetected(id, env)) : [name])))];
  if (ids.length === 0) return usage(out, `mcp ${sub}: no assistant was found on this computer. Name one: ${IDS().join(', ')}`);

  let command: string[] = [];
  if (sub === 'add') {
    const dirs = folders(given, env);
    if (typeof dirs === 'string') return usage(out, dirs);
    const self = selfCommand();
    if (self.some((part) => part.split(path.sep).includes('_npx'))) {
      return usage(out, 'mcp add: this program runs from a temporary npx folder that can be deleted. Install it first: npm install -g @attentionform/astra');
    }
    command = [...self, 'mcp', ...dirs.flatMap((dir) => ['--allowed-dir', dir])];
  }

  const results: Result[] = ids.map((id) => {
    try {
      return { assistant: id, ...(sub === 'add' ? register(id, command, env) : unregister(id, env)) };
    } catch (err: unknown) {
      return failure(id, err);
    }
  });
  for (const r of results) {
    if ('error' in r) print(out, `${r.assistant}: not changed. ${r.error}. ${r.remedy}`);
    else {
      print(out, `${r.assistant}: ${r.action} in ${r.file}${r.backup ? ` (before: ${r.backup})` : ''}`);
      if (sub === 'add' && r.previous) print(out, `  replaced: ${r.previous.join(' ')}`);
    }
  }
  if (sub === 'add' && results.some((r) => !('error' in r))) {
    print(out, `The assistant may read and write: ${command.filter((_, i) => command[i - 1] === '--allowed-dir').join(', ')}\nRestart the assistant to load it.`);
  }
  const failed = results.filter((r): r is Extract<Result, { error: string }> => 'error' in r);
  if (failed.length > 0) {
    return failWithCode(out, `the settings were not changed for ${failed.map((r) => r.assistant).join(', ')}: ${failed[0].error}`, 'E_IO', { results }, failed[0].remedy);
  }
  printJson(out, { ok: true, command: 'mcp', version: CLI_VERSION, results });
  return EXIT_OK;
}
