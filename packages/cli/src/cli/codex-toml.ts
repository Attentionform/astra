/**
 * Changes the command of the `astra` entry in Codex's settings file where it stands. Only the values of `command` and `args` are written:
 * every other byte of the file stays, however the entry is spelled. The result is read back with a TOML parser and must say what the file
 * said, with the new command and nothing else changed, or no change is made.
 */
import { isDeepStrictEqual } from 'util';
import { parse } from 'smol-toml';

interface Setting {
  path: string[];
  keyStart: number;
  keyEnd: number;
  valueStart: number;
  valueEnd: number;
  /** Inside `{ … }`, where a further setting is added after a comma and not on a new line. */
  inline: boolean;
}

/** Where each setting of a TOML text is. It reads only enough of the language to find them; `setCodexCommand` checks what it did. */
function settings(text: string): Setting[] {
  const found: Setting[] = [];
  let at = 0;
  let table: string[] = [];
  const fail = (): never => {
    throw new Error(`the settings file could not be read at character ${at}`);
  };
  const eat = (char: string) => (text[at] === char ? void at++ : fail());
  /** Past spaces, and with `lines` past line ends and comments too. */
  const skip = (lines: boolean) => {
    const blank = lines ? /(?:\s|#[^\n]*)*/y : /[ \t]*/y;
    blank.lastIndex = at;
    blank.exec(text);
    at = blank.lastIndex;
  };
  const quoted = (): string => {
    const start = at;
    const mark = text[at]!;
    const long = text.startsWith(mark.repeat(3), at);
    const end = long ? mark.repeat(3) : mark;
    for (at += end.length; at < text.length && !text.startsWith(end, at); at++) if (mark === '"' && text[at] === '\\') at++;
    if (at >= text.length) fail();
    at += end.length;
    // A text of several lines may end in quotes of its own before the closing three.
    while (long && text[at] === mark) at++;
    return text.slice(start + end.length, at - end.length);
  };
  const key = (): string[] => {
    const parts: string[] = [];
    for (;;) {
      skip(false);
      if (text[at] === '"' || text[at] === "'") parts.push(quoted());
      else {
        const bare = /[A-Za-z0-9_-]+/y;
        bare.lastIndex = at;
        parts.push(bare.exec(text)?.[0] ?? fail());
        at = bare.lastIndex;
      }
      const end = at;
      skip(false);
      if (text[at] !== '.') {
        at = end;
        return parts;
      }
      at++;
    }
  };
  const setting = (under: string[] | null, inline: boolean) => {
    const keyStart = at;
    const name = key();
    const keyEnd = at;
    skip(false);
    eat('=');
    skip(false);
    const path = under === null ? null : [...under, ...name];
    const valueStart = at;
    value(path);
    if (path !== null) found.push({ path, keyStart, keyEnd, valueStart, valueEnd: at, inline });
  };
  const value = (path: string[] | null): void => {
    const open = text[at];
    if (open === '"' || open === "'") void quoted();
    else if (open === '[' || open === '{') {
      const close = open === '[' ? ']' : '}';
      at++;
      for (skip(true); text[at] !== close; skip(true)) {
        if (at >= text.length) fail();
        if (open === '[') value(null);
        else setting(path, true);
        skip(true);
        if (text[at] === ',') at++;
      }
      at++;
    } else {
      const plain = /[^,\]}#\r\n]*/y;
      plain.lastIndex = at;
      at += plain.exec(text)![0].trimEnd().length;
    }
  };
  for (skip(true); at < text.length; skip(true)) {
    if (text[at] === '[') {
      const list = text[at + 1] === '[';
      at += list ? 2 : 1;
      const name = key();
      skip(false);
      eat(']');
      if (list) eat(']');
      // A table of a list is never the entry.
      table = list ? [...name, '[]'] : name;
    } else setting(table, false);
  }
  return found;
}

const list = (words: string[]) => `[${words.map((word) => JSON.stringify(word)).join(', ')}]`;

/** The settings text with the `astra` entry starting `command`. Throws when that cannot be done without touching anything else. */
export function setCodexCommand(text: string, command: string[]): string {
  const [program, ...args] = command;
  // A byte order mark stays in the file; the TOML parser does not take one.
  if (text.startsWith('\uFEFF')) return `\uFEFF${setCodexCommand(text.slice(1), command)}`;
  const all = settings(text);
  const find = (name: string) => all.find((setting) => isDeepStrictEqual(setting.path, ['mcp_servers', 'astra', name]));
  const at = find('command');
  if (!at) throw new Error('the astra entry has no command in the settings file');
  const edits: Array<[number, number, string]> = [[at.valueStart, at.valueEnd, JSON.stringify(program)]];
  const old = find('args');
  if (old) edits.push([old.valueStart, old.valueEnd, list(args)]);
  else {
    const name = text.slice(at.keyStart, at.keyEnd).replace(/command(["']?)$/, 'args$1');
    if (at.inline) edits.push([at.valueEnd, at.valueEnd, `, ${name} = ${list(args)}`]);
    else {
      const indent = /[ \t]*$/.exec(text.slice(0, at.keyStart))![0];
      const newline = text.indexOf('\n', at.valueEnd);
      // The line end of this line, not of a text elsewhere in the file.
      const crlf = newline > 0 && text[newline - 1] === '\r';
      const eol = crlf ? '\r\n' : '\n';
      const end = newline < 0 ? text.length : newline - (crlf ? 1 : 0);
      edits.push([end, end, `${eol}${indent}${name} = ${list(args)}`]);
    }
  }
  const changed = edits.sort((a, b) => b[0] - a[0]).reduce((whole, [from, to, value]) => whole.slice(0, from) + value + whole.slice(to), text);
  const wanted = parse(text) as { mcp_servers?: { astra?: Record<string, unknown> } };
  if (typeof wanted.mcp_servers?.astra !== 'object') throw new Error('the astra entry is not written in a way that can be changed');
  Object.assign(wanted.mcp_servers.astra, { command: program, args });
  if (!isDeepStrictEqual(parse(changed), wanted)) throw new Error('the change would have altered other settings');
  return changed;
}
