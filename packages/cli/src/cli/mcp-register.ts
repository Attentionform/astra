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

export const SERVER_KEY = 'astra';

export interface Env {
  home: string;
  platform: NodeJS.Platform;
  vars: NodeJS.ProcessEnv;
}

export const currentEnv = (): Env => ({ home: os.homedir(), platform: process.platform, vars: process.env });

interface JsonAssistant {
  kind: 'json';
  label: string;
  /** The settings file. */
  file(env: Env): string;
  /** The folders of which one shows that the assistant is used on this computer. */
  folders(env: Env): string[];
  key: string;
  entry(command: string[]): Record<string, unknown>;
}

interface CliAssistant {
  kind: 'cli';
  label: string;
  program: string;
  file(env: Env): string;
  add(command: string[]): string[][];
  remove: string[];
  /** The command of the `astra` entry, or null when there is none. */
  current(env: Env): string[] | null;
}

export type Assistant = JsonAssistant | CliAssistant;

const stdio = ([command, ...args]: string[]) => ({ command, args });

const configHome = (env: Env) => env.vars.XDG_CONFIG_HOME || path.join(env.home, '.config');

function vscodeUserFolder(env: Env): string {
  if (env.platform === 'win32') return path.join(env.vars.APPDATA || path.join(env.home, 'AppData', 'Roaming'), 'Code', 'User');
  if (env.platform === 'darwin') return path.join(env.home, 'Library', 'Application Support', 'Code', 'User');
  return path.join(configHome(env), 'Code', 'User');
}

function opencodeFile(env: Env): string {
  const dir = path.join(configHome(env), 'opencode');
  const jsonc = path.join(dir, 'opencode.jsonc');
  return fs.existsSync(jsonc) ? jsonc : path.join(dir, 'opencode.json');
}

const claudeFile = (env: Env) => path.join(env.vars.CLAUDE_CONFIG_DIR || env.home, '.claude.json');
const codexFile = (env: Env) => path.join(env.vars.CODEX_HOME || path.join(env.home, '.codex'), 'config.toml');

export const ASSISTANTS: Record<string, Assistant> = {
  claude: {
    kind: 'cli',
    label: 'Claude Code',
    program: 'claude',
    file: claudeFile,
    // `claude mcp add` refuses a name that is there, so the old entry goes first.
    add: (command) => [['mcp', 'remove', '--scope', 'user', SERVER_KEY], ['mcp', 'add', '--scope', 'user', SERVER_KEY, '--', ...command]],
    remove: ['mcp', 'remove', '--scope', 'user', SERVER_KEY],
    current: (env) => {
      const entry = (readJson(claudeFile(env))?.mcpServers as Record<string, { command?: string; args?: string[] }> | undefined)?.[SERVER_KEY];
      return entry?.command ? [entry.command, ...(entry.args ?? [])] : null;
    },
  },
  codex: {
    kind: 'cli',
    label: 'OpenAI Codex',
    program: 'codex',
    file: codexFile,
    add: (command) => [['mcp', 'add', SERVER_KEY, '--', ...command]],
    remove: ['mcp', 'remove', SERVER_KEY],
    current: (env) => {
      const found = findProgram('codex', env);
      if (!found) return null;
      const result = spawn.sync(found, ['mcp', 'get', SERVER_KEY, '--json'], { encoding: 'utf8', timeout: 30_000, env: env.vars });
      if (result.status !== 0) return null;
      try {
        const data = JSON.parse(String(result.stdout)) as { transport?: { command?: string; args?: string[] }; command?: string; args?: string[] };
        const entry = data.transport ?? data;
        return entry.command ? [entry.command, ...(entry.args ?? [])] : null;
      } catch {
        return null;
      }
    },
  },
  gemini: {
    kind: 'json',
    label: 'Gemini CLI',
    file: (env) => path.join(env.home, '.gemini', 'settings.json'),
    folders: (env) => [path.join(env.home, '.gemini', 'tmp'), path.join(env.home, '.gemini', 'settings.json')],
    key: 'mcpServers',
    entry: stdio,
  },
  antigravity: {
    kind: 'json',
    label: 'Antigravity',
    file: (env) => path.join(env.home, '.gemini', 'config', 'mcp_config.json'),
    folders: (env) => [path.join(env.home, '.gemini', 'config'), path.join(env.home, '.gemini', 'antigravity'), path.join(env.home, '.gemini', 'antigravity-cli')],
    key: 'mcpServers',
    entry: stdio,
  },
  opencode: {
    kind: 'json',
    label: 'opencode',
    file: opencodeFile,
    folders: (env) => [path.join(configHome(env), 'opencode')],
    key: 'mcp',
    entry: (command) => ({ type: 'local', command, enabled: true }),
  },
  cursor: {
    kind: 'json',
    label: 'Cursor',
    file: (env) => path.join(env.home, '.cursor', 'mcp.json'),
    folders: (env) => [path.join(env.home, '.cursor')],
    key: 'mcpServers',
    entry: stdio,
  },
  vscode: {
    kind: 'json',
    label: 'VS Code',
    file: (env) => path.join(vscodeUserFolder(env), 'mcp.json'),
    folders: (env) => [vscodeUserFolder(env)],
    key: 'servers',
    entry: (command) => ({ type: 'stdio', ...stdio(command) }),
  },
};

export function findProgram(name: string, env: Env): string | null {
  const extensions = env.platform === 'win32' ? ['.exe', '.cmd', '.bat'] : [''];
  for (const dir of (env.vars.PATH ?? env.vars.Path ?? '').split(path.delimiter)) {
    if (!dir) continue;
    for (const extension of extensions) {
      const candidate = path.join(dir, name + extension);
      try {
        if (fs.statSync(candidate).isFile()) return candidate;
      } catch {
        /* not here */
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

/** Copies the file beside itself before it is changed. Null when there is no file yet. */
function backUp(file: string): string | null {
  if (!fs.existsSync(file)) return null;
  const backup = `${file}.astra-backup`;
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

export function currentCommand(id: string, env: Env): string[] | null {
  const assistant = ASSISTANTS[id];
  if (assistant.kind === 'cli') return assistant.current(env);
  const servers = readJson(assistant.file(env))?.[assistant.key] as Record<string, unknown> | undefined;
  return commandOf(servers?.[SERVER_KEY]);
}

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

export function register(id: string, command: string[], env: Env): Change {
  const assistant = ASSISTANTS[id];
  const file = assistant.file(env);
  const previous = currentCommand(id, env);
  if (same(previous, command)) return { file, action: 'unchanged' };
  const action: Change['action'] = previous ? 'updated' : 'added';
  const backup = backUp(file);
  if (assistant.kind === 'cli') {
    const steps = assistant.add(command);
    for (const [index, args] of steps.entries()) {
      const { status, output } = runProgram(assistant, args, env);
      // Only the last step adds the entry: an earlier one removes an entry that may not be there.
      if (status !== 0 && index === steps.length - 1) {
        throw Object.assign(new Error(`\`${assistant.program} ${args.slice(0, 2).join(' ')}\` failed: ${output.slice(0, 400)}`), {
          remedy: backup ? `the settings from before are in "${backup}"` : `add the server with \`${assistant.program} mcp add\``,
        });
      }
    }
  } else {
    let text = readText(file) ?? '';
    if (text.trim() === '') text = '{}\n';
    parseSettings(text, file);
    replaceFile(file, applyEdits(text, modify(text, [assistant.key, SERVER_KEY], assistant.entry(command), FORMAT)));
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
    const text = readText(file) as string;
    replaceFile(file, applyEdits(text, modify(text, [assistant.key, SERVER_KEY], undefined, FORMAT)));
  }
  return { file, action: 'removed', previous, ...(backup ? { backup } : {}) };
}
