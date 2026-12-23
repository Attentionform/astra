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

export type InstallKind = 'standalone' | 'homebrew' | 'winget' | 'npm-global' | 'npm-project' | 'pnpm' | 'yarn' | 'npx' | 'source';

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
    // The operating system's own answer: on Windows it also gives the long name of a folder written the short way (RUNNER~1).
    return fs.realpathSync.native(file);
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
  const at = parts.lastIndexOf('node_modules');
  // Only our two programs: the name goes into an npm command, and on Windows through the command interpreter.
  const inPackage = at >= 0 && parts[at + 1] === '@attentionform' && (parts[at + 2] === 'astra' || parts[at + 2] === 'astra-mcp-server');
  const pkg = inPackage ? (`@attentionform/${parts[at + 2]}` as Install['pkg']) : undefined;
  const lower = parts.map((part) => part.toLowerCase());
  // Runs that are thrown away: npx, `pnpm dlx`, `yarn dlx` and bunx.
  const thrownAway = lower.some((part, i) => /^(dlx-\d+|bunx-\d+.*|xfs-[0-9a-f]{8})$/.test(part) || (part === 'dlx' && /^pnpm(-cache)?$/.test(lower[i - 1] ?? '')));
  if (parts.includes('_npx') || thrownAway) return { kind: 'npx', pkg, file };
  if (script !== undefined) {
    if (!inPackage) return { kind: 'source', file };
    // `pnpm/global/…` and `global/5/.pnpm/…` are pnpm's; `yarn/global` and `Yarn/Data/global` are Yarn's.
    if (lower.some((part, i) => part === 'global' && (lower[i - 1] === 'pnpm' || lower[i + 2] === '.pnpm'))) return { kind: 'pnpm', pkg, file };
    if (lower.some((part, i) => part === 'global' && (lower[i - 1] === 'yarn' || lower[i - 2] === 'yarn'))) return { kind: 'yarn', pkg, file };
    const above = parts.slice(0, at).join(path.sep);
    // A global npm install is `<prefix>/lib/node_modules` with a link in `<prefix>/bin` on Linux and macOS, and `<prefix>\node_modules`
    // beside the .cmd shims on Windows. Without the link or the shim it is a folder of a project that only looks like one.
    if (platform === 'win32') {
      return fs.existsSync(path.join(above, `${parts[at + 2]}.cmd`)) ? { kind: 'npm-global', pkg, file, prefix: above } : { kind: 'npm-project', pkg, file };
    }
    const prefix = path.dirname(above);
    return path.basename(above) === 'lib' && fs.existsSync(path.join(prefix, 'bin', parts[at + 2]!)) ? { kind: 'npm-global', pkg, file, prefix } : { kind: 'npm-project', pkg, file };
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

export const releaseBase = (vars: NodeJS.ProcessEnv): string => vars.ASTRA_DOWNLOAD_BASE?.trim() || RELEASES;

/**
 * The address of a release file, when nothing on the way can change what it holds: HTTPS, this computer itself, or a folder of this
 * computer. What is read from there is run as the installer.
 */
function releaseAddress(text: string): URL {
  const url = new URL(text.trim());
  const here = url.hostname === 'localhost' || url.hostname === '127.0.0.1';
  // A path that starts with two slashes names another computer (`file:////server/share`).
  const local = url.protocol === 'file:' && url.hostname === '' && !url.pathname.startsWith('//') && !/%5c/i.test(url.pathname);
  if (url.protocol === 'https:' || (url.protocol === 'http:' && here) || local) return url;
  throw new Error(`a release is read only over https, from a folder of this computer or from this computer itself, not from ${text.trim()}`);
}

/** The text of a release file, from the web or, for a `file://` base, from disk. */
export async function releaseFile(url: string, timeoutMs: number): Promise<string> {
  let address = releaseAddress(url);
  if (address.protocol === 'file:') return fs.readFileSync(fileURLToPath(address), 'utf8');
  const signal = AbortSignal.timeout(timeoutMs);
  // Redirects are followed here, so that each address is judged before anything is asked of it.
  for (let hop = 0; hop <= 10; hop++) {
    const answer = await fetch(address, { signal, redirect: 'manual' });
    const next = answer.status >= 300 && answer.status < 400 ? answer.headers.get('location') : null;
    if (next === null) {
      if (!answer.ok) throw new Error(`${url} answered ${answer.status}`);
      return answer.text();
    }
    const to = releaseAddress(new URL(next, address).href);
    if (to.protocol === 'file:') throw new Error(`${url} redirects to a file`);
    address = to;
  }
  throw new Error(`${url} has too many redirects`);
}

/** Why the release address cannot be used, or null. */
export function refusedAddress(base: string): string | null {
  try {
    releaseAddress(base);
    return null;
  } catch (err: unknown) {
    return err instanceof Error ? err.message : String(err);
  }
}

/** How to run npm with the Node of a program: npm's own script beside it, else `npm` from PATH. */
export function npmCommand(node: string): string[] {
  // Beside the path as given first: Homebrew keeps npm beside its link to Node, not beside the Node it links to.
  const dirs = path.isAbsolute(node) ? [...new Set([path.dirname(node), path.dirname(realPath(node))])] : [];
  for (const dir of dirs) {
    for (const rel of [['node_modules'], ['..', 'lib', 'node_modules'], ['..', 'libexec', 'lib', 'node_modules']]) {
      const cli = path.join(dir, ...rel, 'npm', 'bin', 'npm-cli.js');
      if (fs.existsSync(cli)) return [node, cli];
    }
  }
  return ['npm'];
}

/** The newest version that the channel of an install offers: its npm registry, or the releases on GitHub. */
export async function latestVersion(install: Install, vars: NodeJS.ProcessEnv = process.env, node: string = process.execPath, timeoutMs = 8_000): Promise<string> {
  let found: string | undefined;
  if (install.pkg !== undefined || ['npm-global', 'npm-project', 'pnpm', 'yarn', 'npx'].includes(install.kind)) {
    let [program, ...first] = npmCommand(node);
    // On Windows `npm` is a .cmd file, which only the command interpreter runs. The arguments are fixed words and a package name of ours.
    if (program === 'npm' && process.platform === 'win32') [program, first] = ['cmd.exe', ['/d', '/s', '/c', 'npm']];
    // npm itself, so that a private registry or a proxy of the company applies.
    found = await new Promise<string>((resolve, reject) => {
      execFile(program, [...first, 'view', install.pkg ?? '@attentionform/astra', 'version'], { env: { ...vars, npm_config_update_notifier: 'false' }, timeout: timeoutMs }, (err, stdout) =>
        err ? reject(err) : resolve(String(stdout).trim()),
      );
    });
  } else {
    const sums = await releaseFile(`${releaseBase(vars)}/latest/download/SHA256SUMS`, timeoutMs);
    found = /\sastra-(\d+\.\d+\.\d+)-(?:linux|darwin|win32)-/.exec(sums)?.[1];
  }
  // The text goes into messages that a person and an assistant read, so only a version number passes.
  if (found === undefined || !VERSION.test(found)) throw new Error('the answer names no version');
  return found;
}

/** What was last seen for one channel: an npm package, or `release`. */
export interface ChannelState {
  checkedAt?: number;
  latest?: string;
  shownAt?: number;
}

export interface UpdateState {
  /** False when the person turned the notice off. */
  notices?: boolean;
  /** The person keeps more than one copy on purpose. */
  keepCopies?: boolean;
  channels?: Record<string, ChannelState>;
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

/** Keeps what was seen, per channel. A folder that cannot be written means no memory, never a failure of the command. */
export function writeState(change: UpdateState, file: string = stateFile()): void {
  try {
    const before = readState(file);
    const channels = { ...before.channels };
    for (const [name, seen] of Object.entries(change.channels ?? {})) channels[name] = { ...channels[name], ...seen };
    fs.mkdirSync(path.dirname(file), { recursive: true });
    // Written beside it and renamed, so that another program never reads half a file.
    const next = `${file}.${process.pid}.tmp`;
    try {
      fs.writeFileSync(next, `${JSON.stringify({ ...before, ...change, channels }, null, 2)}\n`);
      fs.renameSync(next, file);
    } finally {
      fs.rmSync(next, { force: true });
    }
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
  const channel = channelOf(install);
  writeState({ channels: { [channel]: { checkedAt: Date.now() } } }, file);
  try {
    const latest = await latestVersion(install, vars, node);
    writeState({ channels: { [channel]: { latest } } }, file);
  } catch {
    /* asked again tomorrow */
  }
}

/** The newer version that the last check saw for this install, or null. */
export function newerVersion(install: Install, current: string, state: UpdateState): string | null {
  const latest = state.channels?.[channelOf(install)]?.latest;
  if (latest === undefined || !VERSION.test(latest)) return null;
  return compareVersions(latest, current) > 0 ? latest : null;
}

/** The line that the MCP server adds to a reply, for the assistant to pass on. */
export function assistantNotice(install: Install, current: string, latest: string): string {
  const head = `ASTra ${latest} is available; this server is ${current}. Tell the user, and change nothing before they agree.`;
  if (install.kind === 'npx') return `${head} This server runs through npx: they change the version in the settings entry of this assistant.`;
  if (install.kind !== 'npm-global' && install.kind !== 'standalone') return `${head} They update it with the tool that installed it.`;
  const update =
    install.pkg === '@attentionform/astra-mcp-server' ? `npm install -g --prefix "${install.prefix}" ${install.pkg}@${latest}` : 'astra update --yes';
  return `${head} If they agree, run \`${update}\` (or give them the command), then they restart the assistant.`;
}

/**
 * The background check of an MCP server: at most once a day, without holding up the start. `notice` gets the line as soon as a newer version
 * is known, from the last check or from this one.
 */
export async function serverUpdateCheck(current: string, notice: (line: string) => void, vars: NodeJS.ProcessEnv = process.env, command: readonly string[] = ownCommand()): Promise<void> {
  const install = installOf(command);
  const file = stateFile(vars, vars.HOME || vars.USERPROFILE || os.homedir());
  if (!noticesAllowed(install, vars, readState(file))) return;
  let said: string | null = null;
  const say = () => {
    const latest = newerVersion(install, current, readState(file));
    if (latest !== null && latest !== said) notice(assistantNotice(install, current, (said = latest)));
  };
  // What the last check saw goes with the first reply; asking again takes longer than a first call.
  say();
  if (Date.now() - (readState(file).channels?.[channelOf(install)]?.checkedAt ?? 0) >= DAY) {
    await refreshState(install, vars, file, command[0]);
    say();
  }
}
