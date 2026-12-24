/** What a person set in an `astra` entry, and how it stays when the entry is written again. */
import { expandHomePath } from '@attentionform/astra-engine/internal';

/** The folders that an entry names with --allowed-dir. */
export function allowedDirs(command: string[] | null): string[] {
  const dirs: string[] = [];
  for (let i = 0; i < (command?.length ?? 0); i++) {
    const part = command![i];
    if (part === '--allowed-dir' && command![i + 1] !== undefined && !command![i + 1].startsWith('-')) dirs.push(command![++i]);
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
  const kept = new Map<string, string[]>();
  for (let i = 0; i < previous.length; i++) {
    const name = nameOf(previous[i]);
    const takesNext = SETTINGS.includes(name) && previous[i] === name && previous[i + 1] !== undefined && !previous[i + 1].startsWith('-');
    // A setting without its value would take the next word for one.
    const whole = SWITCHES.includes(name) || (SETTINGS.includes(name) && (takesNext || previous[i] !== name));
    if (whole && !given.has(name)) kept.set(name, previous.slice(i, takesNext ? i + 2 : i + 1));
    if (takesNext) i++;
  }
  return [...command.slice(0, at + 1), ...[...kept.values()].flat(), ...command.slice(at + 1)];
}
