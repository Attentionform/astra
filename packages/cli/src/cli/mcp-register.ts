/**
 * Adds the ASTra MCP server to the settings of an AI assistant, and takes it out again. Only the `astra` entry is touched.
 *
 * Claude Code and Codex are changed with their own commands, because they own their settings files. The others keep a JSON file that is edited in
 * place, so that comments and every other setting stay as they were. A file that does not parse is refused, never rewritten.
 * Each location was read from the assistant's own documentation (December 2026).
 */
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import spawn from 'cross-spawn';
import { applyEdits, modify, parse, type ParseError } from 'jsonc-parser';
import { setCodexCommand } from './codex-toml';
import { withServerFlags } from './entry-kept';

export const SERVER_KEY = 'astra';

export interface Env {
  home: string;
  platform: NodeJS.Platform;
  vars: NodeJS.ProcessEnv;
  /** Where the system says the Documents folder is, on a system that lets it be moved. */
  documents?: () => string | null;
}

/** On Windows the Documents folder can be moved, as OneDrive does, so Windows is asked where it is. Null when it does not say. */
function windowsDocuments(): string | null {
  const powershell = path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
  const script = "[Console]::OutputEncoding = [Text.Encoding]::UTF8; [Environment]::GetFolderPath('MyDocuments')";
  const result = spawn.sync(powershell, ['-NoProfile', '-NonInteractive', '-Command', script], { encoding: 'utf8', timeout: 10_000 });
  const found = result.status === 0 ? result.stdout.replace(/^\uFEFF/, '').trim() : '';
  return path.isAbsolute(found) ? found : null;
}

/** Windows answers for the signed-in account, so it is not asked when the home folder is set to another place. */
export const currentEnv = (): Env => {
  const env: Env = { home: os.homedir(), platform: process.platform, vars: process.env };
  if (env.platform === 'win32' && path.resolve(env.home).toLowerCase() === path.resolve(os.userInfo().homedir).toLowerCase()) env.documents = windowsDocuments;
  return env;
};

export const documentsFolder = (env: Env): string => env.documents?.() ?? path.join(env.home, 'Documents');

interface JsonAssistant {
  kind: 'json';
  label: string;
  /** The settings file. */
  file(env: Env): string;
  /** The folders of which one shows that the assistant is used on this computer. */
  folders(env: Env): string[];
  /** Where in the file the servers are listed. */
  at: string[];
  /** Where an earlier version of the assistant listed them. An entry found there is moved. */
  earlierAt?: string[];
  entry(command: string[]): Record<string, unknown>;
}

interface CliAssistant {
  kind: 'cli';
  label: string;
  program: string;
  file(env: Env): string;
  /** `vars` are the environment variables the entry had, to be given to the new one. */
  add(command: string[], vars: Record<string, string>): string[][];
  remove: string[];
  /** The command of the `astra` entry, or null when there is none. */
  current(env: Env): string[] | null;
  /** The environment variables of the `astra` entry. */
  variables(env: Env): Record<string, string>;
}

export type Assistant = JsonAssistant | CliAssistant;

const stdio = ([command, ...args]: string[]) => ({ command, args });

const configHome = (env: Env) => env.vars.XDG_CONFIG_HOME || path.join(env.home, '.config');

function vscodeUserFolder(env: Env): string {
  if (env.platform === 'win32') return path.join(env.vars.APPDATA || path.join(env.home, 'AppData', 'Roaming'), 'Code', 'User');
  if (env.platform === 'darwin') return path.join(env.home, 'Library', 'Application Support', 'Code', 'User');
  return path.join(configHome(env), 'Code', 'User');
}

/** Where the Copilot agent of VS Code (and the Copilot command line) keeps its own servers. The `mcp.json` of the VS Code profile is for the harness that VS Code has deprecated. */
const copilotHome = (env: Env) => env.vars.COPILOT_HOME || path.join(env.home, '.copilot');

function opencodeFile(env: Env): string {
  const dir = path.join(configHome(env), 'opencode');
  const jsonc = path.join(dir, 'opencode.jsonc');
  return fs.existsSync(jsonc) ? jsonc : path.join(dir, 'opencode.json');
}

const claudeFile = (env: Env) => path.join(env.vars.CLAUDE_CONFIG_DIR || env.home, '.claude.json');
const codexFile = (env: Env) => path.join(env.vars.CODEX_HOME || path.join(env.home, '.codex'), 'config.toml');

const envFlags = (flag: string, vars: Record<string, string>): string[] => Object.entries(vars).flatMap(([name, value]) => [flag, `${name}=${value}`]);

const stringMap = (value: unknown): Record<string, string> =>
  value !== null && typeof value === 'object' ? Object.fromEntries(Object.entries(value).filter((e): e is [string, string] => typeof e[1] === 'string')) : {};

type CodexTransport = { command?: string; args?: string[]; env?: unknown };

/** Codex's `astra` entry. Null when Codex says it has none; a Codex that fails or answers something else is an error, not an empty answer. */
function codexEntry(env: Env): CodexTransport | null {
  // Without its settings file Codex holds no entry, and a Codex that was never used may not even start.
  if (!fs.existsSync(codexFile(env))) return null;
  const found = findProgram('codex', env);
  if (!found) return null;
  const result = spawn.sync(found, ['mcp', 'get', SERVER_KEY, '--json'], { encoding: 'utf8', timeout: 30_000, env: env.vars });
  if (result.error) throw result.error;
  const said = `${String(result.stderr)}${String(result.stdout)}`.trim();
  if (result.status !== 0) {
    if (result.status !== null && /no mcp server named/i.test(said)) return null;
    throw Object.assign(new Error(`\`codex mcp get\` failed: ${said.slice(0, 300) || (result.signal ? `ended by ${result.signal}` : `exit status ${result.status}`)}`), { remedy: 'run `codex mcp get astra` to see why, then retry' });
  }
  try {
    const data = JSON.parse(String(result.stdout)) as CodexTransport & { transport?: CodexTransport };
    return data.transport ?? data;
  } catch {
    throw Object.assign(new Error('`codex mcp get --json` did not answer with JSON'), { remedy: 'update Codex, or add the server with `codex mcp add`' });
  }
}

export const ASSISTANTS: Record<string, Assistant> = {
  claude: {
    kind: 'cli',
    label: 'Claude Code',
    program: 'claude',
    file: claudeFile,
    // `claude mcp add` refuses a name that is there, so the old entry goes first.
    // The name comes before -e: Claude's -e takes every word up to the next option.
    add: (command, vars) => [['mcp', 'remove', '--scope', 'user', SERVER_KEY], ['mcp', 'add', '--scope', 'user', SERVER_KEY, ...envFlags('-e', vars), '--', ...command]],
    remove: ['mcp', 'remove', '--scope', 'user', SERVER_KEY],
    current: (env) => {
      const entry = (readJson(claudeFile(env))?.mcpServers as Record<string, { command?: string; args?: string[] }> | undefined)?.[SERVER_KEY];
      return entry?.command ? [entry.command, ...(entry.args ?? [])] : null;
    },
    variables: (env) => stringMap((readJson(claudeFile(env))?.mcpServers as Record<string, { env?: unknown }> | undefined)?.[SERVER_KEY]?.env),
  },
  codex: {
    kind: 'cli',
    label: 'OpenAI Codex',
    program: 'codex',
    file: codexFile,
    // `codex mcp add` replaces an entry of the same name.
    add: (command, vars) => [['mcp', 'add', ...envFlags('--env', vars), SERVER_KEY, '--', ...command]],
    remove: ['mcp', 'remove', SERVER_KEY],
    current: (env) => {
      const entry = codexEntry(env);
      return entry?.command ? [entry.command, ...(entry.args ?? [])] : null;
    },
    variables: (env) => stringMap(codexEntry(env)?.env),
  },
  gemini: {
    kind: 'json',
    label: 'Gemini CLI',
    file: (env) => path.join(env.home, '.gemini', 'settings.json'),
    folders: (env) => [path.join(env.home, '.gemini', 'tmp'), path.join(env.home, '.gemini', 'settings.json')],
    at: ['mcpServers'],
    entry: stdio,
  },
  antigravity: {
    kind: 'json',
    label: 'Antigravity',
    file: (env) => path.join(env.home, '.gemini', 'config', 'mcp_config.json'),
    folders: (env) => [path.join(env.home, '.gemini', 'config'), path.join(env.home, '.gemini', 'antigravity'), path.join(env.home, '.gemini', 'antigravity-cli')],
    at: ['mcpServers'],
    entry: stdio,
  },
  opencode: {
    kind: 'json',
    label: 'opencode',
    file: opencodeFile,
    folders: (env) => [path.join(configHome(env), 'opencode')],
    at: ['mcp', 'servers'],
    earlierAt: ['mcp'],
    entry: (command) => ({ type: 'local', command }),
  },
  cursor: {
    kind: 'json',
    label: 'Cursor',
    file: (env) => path.join(env.home, '.cursor', 'mcp.json'),
    folders: (env) => [path.join(env.home, '.cursor')],
    at: ['mcpServers'],
    entry: stdio,
  },
  vscode: {
    kind: 'json',
    label: 'VS Code',
    file: (env) => path.join(copilotHome(env), 'mcp-config.json'),
    folders: (env) => [vscodeUserFolder(env), copilotHome(env)],
    at: ['mcpServers'],
    entry: (command) => ({ type: 'stdio', ...stdio(command), tools: ['*'] }),
  },
};

export function findProgram(name: string, env: Env): string | null {
  const extensions = env.platform === 'win32' ? ['.exe', '.cmd', '.bat'] : [''];
  for (const dir of (env.vars.PATH ?? env.vars.Path ?? '').split(path.delimiter)) {
    if (!dir) continue;
    // Windows allows a quoted folder in PATH.
    const folder = env.platform === 'win32' ? dir.replace(/^"(.*)"$/, '$1') : dir;
    for (const extension of extensions) {
      const candidate = path.join(folder, name + extension);
      try {
        if (!fs.statSync(candidate).isFile()) continue;
        if (env.platform !== 'win32') fs.accessSync(candidate, fs.constants.X_OK);
        return candidate;
      } catch {
        /* not here, or not a program */
      }
    }
  }
  return null;
}

export function isDetected(id: string, env: Env): boolean {
  const assistant = ASSISTANTS[id];
  if (assistant.kind === 'cli') return findProgram(assistant.program, env) !== null;
  return assistant.folders(env).some((folder) => fs.existsSync(folder));
}

const FORMAT = { formattingOptions: { insertSpaces: true, tabSize: 2, eol: '\n' } };

function parseSettings(text: string, file: string): Record<string, unknown> {
  const errors: ParseError[] = [];
  const data = parse(text, errors, { allowTrailingComma: true }) as unknown;
  if (errors.length > 0 || data === null || typeof data !== 'object' || Array.isArray(data)) {
    throw Object.assign(new Error(`"${file}" is not valid JSON, so it was left as it is`), { remedy: 'fix the file, or add the ASTra server to it by hand' });
  }
  return data as Record<string, unknown>;
}

function readText(file: string): string | null {
  try {
    return fs.readFileSync(file, 'utf8').replace(/^\uFEFF/, '');
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code === 'ENOENT') return null;
    throw err;
  }
}

function readJson(file: string): Record<string, unknown> | null {
  const text = readText(file);
  if (text === null || text.trim() === '') return null;
  return parseSettings(text, file);
}

/**
 * Copies the file beside itself before it is changed. Null when there is no file yet. The first copy, the settings from before ASTra ever touched
 * them, is never written again; later runs keep one more copy of the settings from just before. (Two copies, not one per run: the file can hold keys.)
 */
function backUp(file: string): string | null {
  if (!fs.existsSync(file)) return null;
  const first = `${file}.astra-backup`;
  const backup = fs.existsSync(first) ? `${first}-last` : first;
  fs.copyFileSync(file, backup);
  return backup;
}

/** Replaces the file whole. A link (a settings file kept in a dotfiles folder) stays a link, and the permissions stay as they were. */
function replaceFile(file: string, text: string): void {
  const target = fs.existsSync(file) ? fs.realpathSync(file) : file;
  fs.mkdirSync(path.dirname(target), { recursive: true });
  const mode = fs.existsSync(target) ? fs.statSync(target).mode & 0o777 : 0o600;
  const temporary = `${target}.astra-${process.pid}.tmp`;
  try {
    fs.writeFileSync(temporary, text, { mode });
    fs.chmodSync(temporary, mode);
    fs.renameSync(temporary, target);
  } finally {
    fs.rmSync(temporary, { force: true });
  }
}

export interface Change {
  file: string;
  action: 'added' | 'updated' | 'unchanged' | 'removed' | 'absent';
  backup?: string;
  /** The command the entry had before, when this changed or removed it. */
  previous?: string[];
}

const commandOf = (entry: unknown): string[] | null => {
  const e = entry as { command?: string | string[]; args?: string[] } | undefined;
  if (Array.isArray(e?.command)) return e.command;
  return typeof e?.command === 'string' ? [e.command, ...(e.args ?? [])] : null;
};

/** The `astra` entry listed at `at`, if the file has one there. */
function entryAt(data: Record<string, unknown> | null, at: string[]): string[] | null {
  let node: unknown = data;
  for (const part of [...at, SERVER_KEY]) node = (node as Record<string, unknown> | undefined)?.[part];
  return commandOf(node);
}

export function currentCommand(id: string, env: Env): string[] | null {
  const assistant = ASSISTANTS[id];
  if (assistant.kind === 'cli') return assistant.current(env);
  const data = readJson(assistant.file(env));
  return entryAt(data, assistant.at) ?? (assistant.earlierAt ? entryAt(data, assistant.earlierAt) : null);
}

/** The text with the value at `at` set, or taken out when the value is undefined. */
const changed = (text: string, at: string[], value: unknown) => applyEdits(text, modify(text, at, value, FORMAT));

function runProgram(assistant: CliAssistant, args: string[], env: Env): { status: number; output: string } {
  const found = findProgram(assistant.program, env);
  if (!found) {
    throw Object.assign(new Error(`the \`${assistant.program}\` command was not found`), { remedy: `install ${assistant.label}, or put \`${assistant.program}\` on the PATH` });
  }
  const result = spawn.sync(found, args, { encoding: 'utf8', timeout: 60_000, env: env.vars });
  if (result.error) throw result.error;
  return { status: result.status ?? 1, output: `${String(result.stdout)}${String(result.stderr)}`.trim() };
}

const same = (a: string[] | null, b: string[]) => a !== null && a.length === b.length && a.every((part, i) => part === b[i]);

/** Puts back into the entry that Claude Code wrote anew what a person had set in it. */
function keepSettings(file: string, before: string): void {
  const after = readText(file);
  if (after === null) return;
  const entryIn = (text: string) => (parse(text) as { mcpServers?: Record<string, Record<string, unknown>> } | undefined)?.mcpServers?.[SERVER_KEY];
  const old = entryIn(before);
  const now = entryIn(after);
  if (!old || !now) return;
  let text = after;
  for (const [key, value] of Object.entries(old)) {
    if (!['type', 'command', 'args', 'env'].includes(key) && !(key in now)) text = changed(text, ['mcpServers', SERVER_KEY, key], value);
  }
  if (text !== after) replaceFile(file, text);
}

/** Codex's `mcp add` writes its entry anew and drops what a person set in it, so an entry that is there is changed in the file. */
function changeCodexEntry(file: string, command: string[]): void {
  try {
    replaceFile(file, setCodexCommand(fs.readFileSync(file, 'utf8'), command));
  } catch (err: unknown) {
    throw Object.assign(new Error(`the astra entry in "${file}" was left as it is: ${err instanceof Error ? err.message.split('\n')[0] : String(err)}`), {
      remedy: `in that file, set the entry mcp_servers.astra to command = ${JSON.stringify(command[0])} and args = ${JSON.stringify(command.slice(1))}`,
    });
  }
}

export function register(id: string, wanted: string[], env: Env): Change {
  const assistant = ASSISTANTS[id];
  const file = assistant.file(env);
  const previous = currentCommand(id, env);
  const command = withServerFlags(wanted, previous);
  const misplaced = assistant.kind === 'json' && assistant.earlierAt !== undefined && entryAt(readJson(file), assistant.earlierAt) !== null;
  if (same(previous, command) && !misplaced) return { file, action: 'unchanged' };
  const action: Change['action'] = previous ? 'updated' : 'added';
  const backup = backUp(file);
  if (id === 'codex' && previous) changeCodexEntry(file, command);
  else if (assistant.kind === 'cli') {
    const vars = previous ? assistant.variables(env) : {};
    const before = previous ? readText(file) : null;
    const steps = assistant.add(command, vars);
    for (const [index, args] of steps.entries()) {
      const { status, output } = runProgram(assistant, args, env);
      // Only the last step adds the entry: an earlier one removes an entry that may not be there.
      if (status !== 0 && index === steps.length - 1) {
        // The earlier step took the old entry out, so it goes back in.
        let restored = false;
        try {
          restored = previous !== null && runProgram(assistant, assistant.add(previous, vars).at(-1)!, env).status === 0;
          if (restored && before !== null) keepSettings(file, before);
        } catch {
          restored = false; // the first failure is the one to report
        }
        throw Object.assign(new Error(`\`${assistant.program} ${args.slice(0, 2).join(' ')}\` failed: ${output.slice(0, 400)}`), {
          remedy: restored ? 'the entry from before is still there' : backup ? `the entry is gone now; the settings from before are in "${backup}"` : `add the server with \`${assistant.program} mcp add\``,
        });
      }
    }
    if (before !== null) keepSettings(file, before);
  } else {
    let text = readText(file) ?? '';
    if (text.trim() === '') text = '{}\n';
    parseSettings(text, file);
    if (misplaced) text = changed(text, [...assistant.earlierAt!, SERVER_KEY], undefined);
    // Fields that a person added to the entry (env, a timeout, a disabled flag) stay.
    const entryOf = (at: readonly string[]): unknown => {
      let node: unknown = readJson(file);
      for (const part of [...at, SERVER_KEY]) node = (node as Record<string, unknown> | undefined)?.[part];
      return node;
    };
    // Also from the place an earlier release wrote to, which the entry is moved out of.
    const kept = entryOf(assistant.at) ?? (assistant.earlierAt ? entryOf(assistant.earlierAt) : undefined);
    const own = Object.fromEntries(Object.entries((kept ?? {}) as Record<string, unknown>).filter(([key]) => key !== 'command' && key !== 'args'));
    const entry = assistant.entry(command);
    // The tools a person left the assistant stay as they are: all of them are named only in an entry that names none.
    if ('tools' in own) delete entry.tools;
    replaceFile(file, changed(text, [...assistant.at, SERVER_KEY], { ...own, ...entry }));
  }
  return { file, action, ...(backup ? { backup } : {}), ...(previous ? { previous } : {}) };
}

export function unregister(id: string, env: Env): Change {
  const assistant = ASSISTANTS[id];
  const file = assistant.file(env);
  const previous = currentCommand(id, env);
  if (!previous) return { file, action: 'absent' };
  const backup = backUp(file);
  if (assistant.kind === 'cli') {
    const { status, output } = runProgram(assistant, assistant.remove, env);
    if (status !== 0) throw new Error(`\`${assistant.program} mcp remove\` failed: ${output.slice(0, 400)}`);
  } else {
    let text = readText(file) as string;
    for (const at of [assistant.at, assistant.earlierAt]) {
      if (at && entryAt(parseSettings(text, file), at) !== null) text = changed(text, [...at, SERVER_KEY], undefined);
    }
    replaceFile(file, text);
  }
  return { file, action: 'removed', previous, ...(backup ? { backup } : {}) };
}
