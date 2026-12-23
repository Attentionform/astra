/**
 * How ASTra learns that a newer version exists: which install a program is, which version its channel offers, and what was last seen. The
 * command line and the MCP server use these rules. It is the only code of ASTra that opens a connection, and it sends nothing about the user
 * or a document: it asks for the version number that is published.
 */
import { execFile } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

export type InstallKind = 'standalone' | 'homebrew' | 'winget' | 'npm-global' | 'npm-project' | 'npx' | 'source';

export interface Install {
  kind: InstallKind;
  /** The npm package of an npm install. */
  pkg?: '@attentionform/astra' | '@attentionform/astra-mcp-server';
  /** The program of a standalone install, or the script of an npm one, with links followed. */
  file: string;
  /** The npm prefix of a global install. */
  prefix?: string;
}

/** The path with links followed, as far as it exists. */
export function realPath(file: string): string {
  try {
    return fs.realpathSync(file);
  } catch {
    return path.resolve(file);
  }
}

/** The script a command runs, with links followed: `node <script>`, also through the link that npm puts on PATH. Undefined for a program. */
export function scriptOf(command: readonly string[]): string | undefined {
  const given = command[1];
  if (given === undefined || given.startsWith('-')) return undefined;
  const real = realPath(given);
  return /\.[cm]?js$/.test(real) ? real : undefined;
}

/** Whether this process is the compiled standalone program, and how to start it again. */
export function ownCommand(): string[] {
  const compiled = Boolean(process.versions.bun) && /\$bunfs|~BUN/.test(process.argv[1] ?? '');
  return compiled ? [process.execPath] : [process.execPath, process.argv[1] ?? ''];
}

/** Which kind of install a command (the program, or node and its script) starts. */
export function installOf(command: readonly string[], platform: NodeJS.Platform = process.platform): Install {
  const script = scriptOf(command);
  const file = script ?? realPath(command[0]);
  const parts = file.split(/[\\/]/);
  if (parts.includes('_npx')) return { kind: 'npx', file };
  const at = parts.lastIndexOf('node_modules');
  if (script !== undefined) {
    if (at < 0 || parts[at + 1] !== '@attentionform') return { kind: 'source', file };
    const pkg = `@attentionform/${parts[at + 2]}` as Install['pkg'];
    const above = parts.slice(0, at).join(path.sep);
    // A global install is `<prefix>/lib/node_modules` on Linux and macOS, and `<prefix>\node_modules` beside the .cmd shims on Windows.
    if (platform === 'win32') {
      const shim = `${parts[at + 2]}.cmd`;
      return fs.existsSync(path.join(above, shim)) ? { kind: 'npm-global', pkg, file, prefix: above } : { kind: 'npm-project', pkg, file };
    }
    return path.basename(above) === 'lib' && !fs.existsSync(path.join(above, 'package.json'))
      ? { kind: 'npm-global', pkg, file, prefix: path.dirname(above) }
      : { kind: 'npm-project', pkg, file };
  }
  if (parts.includes('Cellar') || parts.includes('homebrew')) return { kind: 'homebrew', file };
  if (parts.includes('WinGet')) return { kind: 'winget', file };
  return { kind: 'standalone', file };
}

const VERSION = /^\d+\.\d+\.\d+$/;

/** -1, 0 or 1 for two versions of the form x.y.z. */
export function compareVersions(a: string, b: string): number {
  const [x, y] = [a, b].map((v) => v.split('.').map(Number));
  for (let i = 0; i < 3; i++) if ((x[i] ?? 0) !== (y[i] ?? 0)) return (x[i] ?? 0) < (y[i] ?? 0) ? -1 : 1;
  return 0;
}

export const RELEASES = 'https://github.com/Attentionform/astra/releases';

export const releaseBase = (vars: NodeJS.ProcessEnv): string => vars.ASTRA_DOWNLOAD_BASE || RELEASES;

/** The text of a release file, from the web or, for a `file://` base, from disk. */
export async function releaseFile(url: string, timeoutMs: number): Promise<string> {
  if (url.startsWith('file://')) return fs.readFileSync(fileURLToPath(url), 'utf8');
  const answer = await fetch(url, { signal: AbortSignal.timeout(timeoutMs), redirect: 'follow' });
  if (!answer.ok) throw new Error(`${url} answered ${answer.status}`);
  return answer.text();
}

/** How to run npm with the Node of a program: npm's own script beside it, else `npm` from PATH. */
export function npmCommand(node: string): string[] {
  const dir = path.dirname(realPath(node));
  for (const cli of [path.join(dir, 'node_modules', 'npm', 'bin', 'npm-cli.js'), path.join(dir, '..', 'lib', 'node_modules', 'npm', 'bin', 'npm-cli.js')]) {
    if (fs.existsSync(cli)) return [node, cli];
  }
  return ['npm'];
}

/** The newest version that the channel of an install offers: its npm registry, or the releases on GitHub. */
export async function latestVersion(install: Install, vars: NodeJS.ProcessEnv = process.env, node: string = process.execPath, timeoutMs = 8_000): Promise<string> {
  let found: string | undefined;
  if (install.kind === 'npm-global' || install.kind === 'npm-project' || install.kind === 'npx') {
    const [program, ...first] = npmCommand(node);
    // npm itself, so that a private registry or a proxy of the company applies.
    found = await new Promise<string>((resolve, reject) => {
      execFile(program, [...first, 'view', install.pkg ?? '@attentionform/astra', 'version'], { env: { ...vars, npm_config_update_notifier: 'false' }, timeout: timeoutMs }, (err, stdout) =>
        err ? reject(err) : resolve(String(stdout).trim()),
      );
    });
  } else {
    const sums = await releaseFile(`${releaseBase(vars)}/latest/download/SHA256SUMS`, timeoutMs);
    found = /\sastra-(\d+\.\d+\.\d+)-/.exec(sums)?.[1];
  }
  // The text goes into messages that a person and an assistant read, so only a version number passes.
  if (found === undefined || !VERSION.test(found)) throw new Error('the answer names no version');
  return found;
}

export interface UpdateState {
  /** False when the person turned the notice off. */
  notices?: boolean;
  /** The person keeps more than one copy on purpose. */
  keepCopies?: boolean;
  checkedAt?: number;
  latest?: string;
  /** The install that `latest` is for: the npm package name, or `release`. */
  channel?: string;
  shownAt?: number;
}

export function stateFile(vars: NodeJS.ProcessEnv = process.env, home: string = os.homedir(), platform: NodeJS.Platform = process.platform): string {
  const base = vars.XDG_CONFIG_HOME || (platform === 'win32' ? vars.APPDATA || path.join(home, 'AppData', 'Roaming') : path.join(home, '.config'));
  return path.join(base, 'astra', 'update.json');
}

export function readState(file: string = stateFile()): UpdateState {
  try {
    const data = JSON.parse(fs.readFileSync(file, 'utf8')) as unknown;
    return typeof data === 'object' && data !== null ? (data as UpdateState) : {};
  } catch {
    return {};
  }
}

/** Keeps what was seen. A folder that cannot be written means no memory, never a failure of the command. */
export function writeState(change: UpdateState, file: string = stateFile()): void {
  try {
    fs.mkdirSync(path.dirname(file), { recursive: true });
    fs.writeFileSync(file, `${JSON.stringify({ ...readState(file), ...change }, null, 2)}\n`);
  } catch {
    /* no memory */
  }
}

export const channelOf = (install: Install): string => install.pkg ?? 'release';

/** Whether this install may look for a newer version and say so: an install that a person updates, with the notice not turned off. */
export function noticesAllowed(install: Install, vars: NodeJS.ProcessEnv, state: UpdateState): boolean {
  if (!['standalone', 'npm-global', 'npx'].includes(install.kind)) return false;
  if (state.notices === false || vars.CI || vars.NO_UPDATE_NOTIFIER) return false;
  if (/^(off|0|false|no)$/i.test(vars.ASTRA_UPDATE_CHECK ?? '')) return false;
  return !fs.existsSync('/.dockerenv');
}

export const DAY = 24 * 60 * 60 * 1000;

/** Asks the channel and keeps the answer. A failed check counts as a check, so that no network means one try a day. */
export async function refreshState(install: Install, vars: NodeJS.ProcessEnv = process.env, file: string = stateFile(vars), node: string = process.execPath): Promise<void> {
  writeState({ checkedAt: Date.now(), channel: channelOf(install) }, file);
  try {
    writeState({ latest: await latestVersion(install, vars, node) }, file);
  } catch {
    /* asked again tomorrow */
  }
}

/** The newer version that the last check saw for this install, or null. */
export function newerVersion(install: Install, current: string, state: UpdateState): string | null {
  if (state.channel !== channelOf(install) || state.latest === undefined || !VERSION.test(state.latest)) return null;
  return compareVersions(state.latest, current) > 0 ? state.latest : null;
}

/** The line that the MCP server adds to a reply, for the assistant to pass on. */
export function assistantNotice(install: Install, current: string, latest: string): string {
  const head = `ASTra ${latest} is available; this server is ${current}. Tell the user, and change nothing before they agree.`;
  if (install.kind === 'npx') return `${head} This server runs through npx: they change the version in the settings entry of this assistant.`;
  const update =
    install.pkg === '@attentionform/astra-mcp-server' ? `npm install -g ${install.pkg}@${latest}` : 'astra update --yes';
  return `${head} If they agree, run \`${update}\` (or give them the command), then they restart the assistant.`;
}

/**
 * The background check of an MCP server: at most once a day, without holding up the start. `notice` gets the line as soon as a newer version
 * is known, from the last check or from this one.
 */
export async function serverUpdateCheck(current: string, notice: (line: string) => void, vars: NodeJS.ProcessEnv = process.env, command: readonly string[] = ownCommand()): Promise<void> {
  const install = installOf(command);
  const file = stateFile(vars);
  if (!noticesAllowed(install, vars, readState(file))) return;
  if (Date.now() - (readState(file).checkedAt ?? 0) >= DAY) await refreshState(install, vars, file, command[0]);
  const latest = newerVersion(install, current, readState(file));
  if (latest !== null) notice(assistantNotice(install, current, latest));
}
