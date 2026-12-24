/**
 * The copies of ASTra on this computer that a person or an assistant starts: the one that runs now, those on PATH, the folder of the install
 * script and those in the settings of the assistants. `update` updates them, `setup` offers to keep one, and `doctor` lists them.
 */
import fs from 'node:fs';
import path from 'node:path';
import spawn from 'cross-spawn';
import { installOf, npmCommand, realPath, scriptOf, type Install, type InstallKind } from '@attentionform/astra-mcp-server/update-check';
import { ASSISTANTS, currentCommand, findProgram, type Env } from './mcp-register';
import { looksLikeAstra } from './entries';
import { CLI_NAME, CLI_VERSION } from './output';
import { selfCommand } from './self-command';
import type { DoctorCheck } from './doctor-cmd';

export interface Copy {
  kind: InstallKind | 'docker';
  pkg?: Install['pkg'];
  /** The program of a standalone install, or the script of an npm one. */
  file: string;
  prefix?: string;
  /** How to start it. */
  command: string[];
  version: string | null;
  /** `terminal`, and the assistants whose entry starts this copy. */
  usedBy: string[];
  /** The copy that runs now. */
  self: boolean;
}

/** The copies that `astra update` updates itself; for the others it says how. */
export const updatable = (copy: Copy): boolean => copy.kind === 'standalone' || copy.kind === 'npm-global';

const exe = (name: string, env: Env): string => (env.platform === 'win32' ? `${name}.exe` : name);

/** A folder of the standalone program has the validator beside it: another program that is also called `astra` has not, and is not touched. */
const isStandalone = (program: string, env: Env): boolean => fs.existsSync(path.join(path.dirname(program), exe('ooxml-validator', env)));

const SCRIPT = /[\\/]node_modules[\\/]@attentionform[\\/]astra(-mcp-server)?[\\/]dist[\\/](cli|index)\.js$/;

/** The Node that belongs to the npm prefix of an install, so that its npm and its global folder are used. */
function nodeFor(script: string, env: Env): string {
  const install = installOf(['node', script], env.platform);
  if (install.prefix !== undefined) {
    const own = env.platform === 'win32' ? path.join(install.prefix, 'node.exe') : path.join(install.prefix, 'bin', 'node');
    if (fs.existsSync(own)) return own;
  }
  return findProgram('node', env) ?? process.execPath;
}

/** The script that a Windows .cmd shim runs: the one it names (npm, pnpm and Yarn write it relative to the shim), else npm's place. */
function shimmedScript(shim: string, name: string): string | null {
  const entry = name === 'astra' ? 'cli.js' : 'index.js';
  let text = '';
  try {
    text = fs.readFileSync(shim, 'utf8');
  } catch {
    /* not readable: npm's place */
  }
  const named = new RegExp(`%~?dp0%?\\\\?([^"%\r\n]*@attentionform[\\\\/]${name}[\\\\/]dist[\\\\/]${entry.replace('.', '\\.')})`).exec(text)?.[1];
  const places = [...(named ? [named.split(/[\\/]/)] : []), ['node_modules', '@attentionform', name, 'dist', entry]];
  return places.map((parts) => path.join(path.dirname(shim), ...parts)).find((script) => fs.existsSync(script)) ?? null;
}

/** The command that a file found on PATH starts, or null when it is not ASTra. */
function commandOfFile(file: string, name: string, env: Env): string[] | null {
  if (file.toLowerCase().endsWith('.cmd')) {
    const script = shimmedScript(file, name);
    return script === null ? null : [nodeFor(script, env), script];
  }
  const real = realPath(file);
  if (SCRIPT.test(real)) return [nodeFor(real, env), real];
  return isStandalone(real, env) ? [real] : null;
}

const isFile = (file: string): boolean => {
  try {
    return fs.statSync(file).isFile();
  } catch {
    return false;
  }
};

function onPath(name: string, env: Env): string[] {
  const endings = env.platform === 'win32' ? ['.exe', '.cmd'] : [''];
  const dirs = (env.vars.PATH ?? env.vars.Path ?? '')
    .split(env.platform === 'win32' ? ';' : ':')
    .map((dir) => (env.platform === 'win32' ? dir.replace(/^"|"$/g, '') : dir))
    .filter(Boolean);
  return dirs.flatMap((dir) => endings.map((ending) => path.join(dir, name + ending))).filter(isFile);
}

/** Where the install script puts the program when no folder is given. */
export function scriptFolder(env: Env): string {
  if (env.vars.ASTRA_INSTALL_DIR) return env.vars.ASTRA_INSTALL_DIR;
  if (env.platform === 'win32') return path.join(env.vars.LOCALAPPDATA || path.join(env.home, 'AppData', 'Local'), 'Programs', 'astra');
  return path.join(env.home, '.local', 'bin');
}

/** The version a copy says it is: from its package, or asked of the program. */
export function versionOf(command: readonly string[]): string | null {
  const script = scriptOf(command);
  if (script !== undefined) {
    try {
      return (JSON.parse(fs.readFileSync(path.join(path.dirname(script), '..', 'package.json'), 'utf8')) as { version?: string }).version ?? null;
    } catch {
      return null;
    }
  }
  const said = spawn.sync(command[0], ['--version'], { encoding: 'utf8', timeout: 20_000 });
  return /(\d+\.\d+\.\d+)/.exec(String(said.stdout ?? ''))?.[1] ?? null;
}

/** What an entry starts, as a copy without its users; null when it is not ASTra or is gone. */
function copyOfEntry(command: string[], env: Env): Found | null {
  const [program, ...rest] = command;
  const name = path.basename(program).replace(/\.(exe|cmd)$/i, '').toLowerCase();
  const astraPackage = rest.map((part) => /^(@attentionform\/astra(?:-mcp-server)?)(?:@(.+))?$/.exec(part)).find(Boolean);
  if (name === 'npx') {
    if (!astraPackage) return null;
    const pinned = /^\d+\.\d+\.\d+$/.test(astraPackage[2] ?? '') ? astraPackage[2] : null;
    return { kind: 'npx', pkg: astraPackage[1] as Install['pkg'], file: `npx ${astraPackage[0]}`, command, version: pinned };
  }
  if (name === 'docker' || name === 'podman') {
    const image = rest.find((part) => /attentionform\/astra/i.test(part));
    return image === undefined ? null : { kind: 'docker', file: image, command, version: null };
  }
  const found = path.isAbsolute(program) ? program : findProgram(program, env);
  // An entry whose program is gone starts nothing: doctor reports it.
  if (found === null || !fs.existsSync(found)) return null;
  const script = scriptOf(command);
  if (script !== undefined && !fs.existsSync(script)) return null;
  if (script !== undefined) return looksLikeAstra([found, script]) || looksLikeAstra(command) ? describe([found, script], env) : null;
  // A program, a link or a .cmd shim: the same rule as for one found on PATH, so that another program called astra is left alone.
  const given = commandOfFile(found, name.startsWith('astra-mcp') ? 'astra-mcp-server' : 'astra', env);
  return given === null || !looksLikeAstra(command) ? null : describe(given, env);
}

/** A copy before its version is asked for, which starts the program: once for each copy, not for each name that leads to it. */
type Found = Omit<Copy, 'usedBy' | 'self' | 'version'> & { version?: string | null };

function describe(command: string[], env: Env): Found {
  const install = installOf(command, env.platform);
  return { ...install, command };
}

/** Which copy an entry starts, to be compared with `copyKey`; null when the entry starts no ASTra that is there. */
export function entryKey(command: string[], env: Env): string | null {
  const found = copyOfEntry(command, env);
  return found === null ? null : copyKey(found, env);
}

/** What tells two copies apart. A program is the file on disk, whatever name or link leads to it; a package is its folder. */
export function copyKey(found: Found, env: Env): string {
  if (found.command.length === 1 || found.kind === 'standalone') {
    try {
      const { dev, ino } = fs.statSync(found.file, { bigint: true });
      if (ino !== 0n) return `${dev}:${ino}`;
    } catch {
      /* not there: by its name */
    }
  }
  return env.platform === 'win32' ? found.file.toLowerCase() : found.file;
}

export function findCopies(env: Env, self: string[] = selfCommand(), selfVersion: string = CLI_VERSION): Copy[] {
  const copies = new Map<string, Copy>();
  const add = (found: Found, user?: string) => {
    const key = copyKey(found, env);
    const copy = copies.get(key) ?? { ...found, version: found.version === undefined ? versionOf(found.command) : found.version, usedBy: [], self: false };
    copies.set(key, copy);
    if (user !== undefined && !copy.usedBy.includes(user)) copy.usedBy.push(user);
    return copy;
  };
  const own = installOf(self, env.platform);
  add({ ...own, command: self, version: selfVersion }).self = true;
  for (const name of ['astra', 'astra-mcp-server']) {
    // The terminal runs the first file of that name, whether or not it is ours.
    for (const [index, file] of onPath(name, env).entries()) {
      const command = commandOfFile(file, name, env);
      if (command !== null) add(describe(command, env), index === 0 ? 'terminal' : undefined);
    }
  }
  const installed = path.join(scriptFolder(env), exe('astra', env));
  if (fs.existsSync(installed) && isStandalone(installed, env)) add(describe([realPath(installed)], env));
  for (const [id, assistant] of Object.entries(ASSISTANTS)) {
    let command: string[] | null;
    try {
      command = currentCommand(id, env);
    } catch {
      continue; // settings that cannot be read are reported by the check of that assistant
    }
    const found = command === null ? null : copyOfEntry(command, env);
    if (found !== null) add(found, assistant.label);
  }
  return [...copies.values()];
}

const KIND: Record<Copy['kind'], string> = {
  standalone: 'installed program',
  'npm-global': 'global npm package',
  'npm-project': 'package of a project',
  pnpm: 'global pnpm package',
  yarn: 'global Yarn package',
  npx: 'run through npx',
  homebrew: 'Homebrew',
  winget: 'WinGet',
  docker: 'Docker image',
  source: 'source checkout',
};

/** A copy as a person reads it. */
export function copyLine(copy: Copy): string {
  const used = [...(copy.self ? ['this command'] : []), ...copy.usedBy];
  return `${copy.version ?? '?'}  ${KIND[copy.kind]}: ${copy.file}${used.length > 0 ? `  (used by: ${used.join(', ')})` : ''}`;
}

/** Takes a copy off this computer by the way it came. Its entries in assistants are moved first by the caller. */
export function removeCopy(copy: Copy, env: Env): void {
  if (copy.kind === 'npm-global') {
    const [program, ...first] = npmCommand(copy.command[0]);
    const result = spawn.sync(program, [...first, 'uninstall', '-g', '--prefix', copy.prefix!, copy.pkg!], { encoding: 'utf8', env: env.vars, timeout: 120_000 });
    if (result.status !== 0) throw new Error(`npm uninstall failed: ${String(result.stderr ?? result.error?.message).slice(0, 300)}`);
    return;
  }
  if (copy.kind !== 'standalone') throw new Error(`${copy.file} is removed with the tool that installed it`);
  const dir = path.dirname(copy.file);
  for (const file of [copy.file, path.join(dir, exe('ooxml-validator', env))]) {
    try {
      fs.rmSync(file, { force: true });
    } catch {
      // A program that runs cannot be deleted on Windows, but it can be renamed, as the install script does.
      fs.renameSync(file, `${file}.${process.pid}.old`);
    }
  }
  fs.rmSync(path.join(dir, 'astra-licenses'), { recursive: true, force: true });
}

/** What `doctor` says about more than one copy; nothing when there is one. */
export function copyChecks(env: Env, self: string[] = selfCommand()): DoctorCheck[] {
  const copies = findCopies(env, self);
  if (copies.length < 2) return [];
  const differ = new Set(copies.filter(updatable).map((copy) => copy.version)).size > 1;
  // One copy a line, under the name of the check.
  const detail = copies.map((copy) => `\n        ${copyLine(copy)}`).join('');
  // More than one copy works; different versions are worth saying, not a fault.
  return [{ name: 'Copies of ASTra', state: 'ok', detail, ...(differ ? { remedy: `they differ in version: \`${CLI_NAME} update\` brings them together` } : {}) }];
}
