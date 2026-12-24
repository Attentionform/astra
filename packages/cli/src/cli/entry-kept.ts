/** What a person set in an `astra` entry, and how it stays when the entry is written again. */
import { expandHomePath } from '@attentionform/astra-engine/internal';

/** The folders that an entry names with --allowed-dir. */
export function allowedDirs(command: string[] | null): string[] {
  const dirs: string[] = [];
  for (let i = 0; i < (command?.length ?? 0); i++) {
    const part = command![i];
    if (part === '--allowed-dir' && command![i + 1] !== undefined) dirs.push(command![++i]);
    else if (part.startsWith('--allowed-dir=')) dirs.push(part.slice('--allowed-dir='.length));
  }
  return dirs;
}

export const folderPath = (dir: string): string => expandHomePath(dir);

/** Options of the server that are not folders: without a value, and with one. */
const SWITCHES = ['--strict-validation', '--allow-client-session-ids'];
const SETTINGS = ['--office-version', '--open-validation-timeout'];
const nameOf = (word: string) => word.split('=')[0];

/** The command with the server options of the one before, unless it names them itself. */
export function withServerFlags(command: string[], previous: string[] | null): string[] {
  const at = command.lastIndexOf('mcp');
  if (previous === null || at < 0) return command;
  const given = new Set(command.map(nameOf));
  const kept: string[] = [];
  for (let i = 0; i < previous.length; i++) {
    const name = nameOf(previous[i]);
    const takesNext = SETTINGS.includes(name) && previous[i] === name && previous[i + 1] !== undefined;
    if (!given.has(name) && (SWITCHES.includes(name) || SETTINGS.includes(name))) kept.push(...previous.slice(i, takesNext ? i + 2 : i + 1));
    if (takesNext) i++;
  }
  return [...command.slice(0, at + 1), ...kept, ...command.slice(at + 1)];
}

/** The keys of Codex's entry that `codex mcp add` writes from what it is given. */
const CODEX_WRITTEN = /^(command|args|env)(\.|$)/;
/** A table header: `[a.b]` or `[[a.b]]`, alone on its line. */
const HEADER = /^\s*\[\[?[A-Za-z0-9_."' -]+\]\]?[ \t]*(#.*)?$/;
const tableName = (header: string) => header.replace(/#.*$/, '').replace(/[[\]"'\s]/g, '');

/** The settings file as its tables, the first one being what stands before any header. */
function tables(text: string): Array<{ name: string; lines: string[] }> {
  const out = [{ name: '', lines: [] as string[] }];
  let open = 0;
  for (const line of text.split('\n')) {
    // Inside a list that goes over several lines, a line such as `["a"]` is a part of it.
    const header = open <= 0 && HEADER.test(line.trimEnd());
    open = header ? 0 : Math.max(0, open + depth(line));
    if (header) out.push({ name: tableName(line), lines: [line] });
    else out.at(-1)!.lines.push(line);
  }
  return out;
}

/** How many brackets a line leaves open, those inside a quoted text not counted. */
function depth(line: string): number {
  const bare = line.replace(/"(?:\\.|[^"\\])*"|'[^']*'/g, '').replace(/#.*$/, '');
  return (bare.match(/[[{]/g)?.length ?? 0) - (bare.match(/[\]}]/g)?.length ?? 0);
}

/** The lines of a table, after its header, without the settings that Codex writes itself. Comments stay with the setting below them. */
function ownSettings(lines: string[]): string[] {
  const kept: string[] = [];
  let waiting: string[] = [];
  for (let i = 1; i < lines.length; i++) {
    const key = /^\s*["']?([A-Za-z0-9_.-]+)["']?\s*=/.exec(lines[i])?.[1];
    if (key === undefined) {
      waiting.push(lines[i]);
      continue;
    }
    const setting = [lines[i]];
    for (let open = depth(lines[i]); open > 0 && i + 1 < lines.length; open += depth(lines[i])) setting.push(lines[++i]);
    if (!CODEX_WRITTEN.test(key)) kept.push(...waiting.filter((line) => line.trim() !== ''), ...setting);
    waiting = [];
  }
  return kept;
}

/** What `codex mcp get --json` says of an entry. */
export interface CodexDescribed {
  enabled?: unknown;
  enabled_tools?: unknown;
  disabled_tools?: unknown;
  startup_timeout_sec?: unknown;
  tool_timeout_sec?: unknown;
  transport?: { cwd?: unknown; env_vars?: unknown };
}

/** The settings of an entry as Codex reads them, for one that is not written as a table of its own (`astra = { … }`, `astra.enabled = …`). */
function describedSettings(entry: CodexDescribed): string[] {
  const { enabled, enabled_tools, disabled_tools, startup_timeout_sec, tool_timeout_sec, transport } = entry;
  const all = { ...(enabled === false ? { enabled } : {}), enabled_tools, disabled_tools, startup_timeout_sec, tool_timeout_sec, cwd: transport?.cwd, env_vars: transport?.env_vars };
  const plain = (value: unknown) => ['string', 'number', 'boolean'].includes(typeof value);
  // An empty list of variables is what Codex says when there are none; an empty list of tools is a choice.
  return Object.entries(all).flatMap(([key, value]) =>
    plain(value) || (Array.isArray(value) && value.every(plain) && !(key === 'env_vars' && value.length === 0)) ? [`${key} = ${JSON.stringify(value)}`] : []
  );
}

/** Codex's settings after it wrote the entry anew, with what a person had set in the entry before. */
export function keepCodexSettings(before: string, after: string, described: CodexDescribed | null = null): string {
  const old = tables(before);
  const now = tables(after);
  const oldMain = old.find((table) => table.name === 'mcp_servers.astra');
  const own = oldMain ? ownSettings(oldMain.lines) : described ? describedSettings(described) : [];
  const main = now.find((table) => table.name === 'mcp_servers.astra');
  if (main) main.lines.splice(1, 0, ...own.filter((line) => !main.lines.includes(line)));
  else if (own.length > 0) {
    // Codex keeps an entry on one line on that line.
    const lines = now.find((table) => table.name === 'mcp_servers')?.lines ?? [];
    const at = lines.findIndex((line) => /^\s*["']?astra["']?\s*=\s*\{.*\}\s*$/.test(line));
    if (at < 0) return after;
    lines[at] = lines[at].replace(/\s*\}\s*$/, `, ${own.join(', ')} }`);
  }
  const has = new Set(now.map((table) => table.name));
  const lost = old.filter((table) => table.name.startsWith('mcp_servers.astra.') && !/^mcp_servers\.astra\.env($|\.)/.test(table.name) && !has.has(table.name));
  const text = now.map((table) => table.lines.join('\n')).join('\n').replace(/^\n/, '');
  return lost.length === 0 ? text : `${text.replace(/\n*$/, '')}\n\n${lost.map((table) => table.lines.join('\n').replace(/\n*$/, '')).join('\n\n')}\n`;
}
