/**
 * `astra session`: edit one document in many steps without paying the start-up of a new process for each step (row 57).
 *
 * A background process (the session daemon) holds the same session store as the MCP server and serves the worker protocol (`docs/worker-protocol.md`) on a
 * local socket. `astra session open <docx>` starts it when it is not running and opens the document in it; `batch`, `call`, `save` and `close` then
 * talk to it, so every step runs against the document that is already open, as an MCP session does. Nothing is written to the file until `save`.
 * The one-off commands (`inspect`, `batch <docx>`, ...) are unchanged and need no daemon.
 *
 *  - Crash: the daemon keeps the open documents in memory, so when it stops or crashes the unsaved edits of its sessions are lost. The next command says so
 *    and names `session open`; the stale socket and state file are cleaned up.
 *  - Concurrent commands: the worker runs the requests of one session one after another in the order they arrive, and requests for different sessions together.
 *  - Unsaved edits: `session stop` refuses while sessions are open (a second `stop --force` closes them), and the daemon never exits on its own while a session is open.
 *  - Environment: the daemon keeps the environment of the command that started it (`OOXML_VALIDATOR_CLI`, `ASTRA_AUTHOR`, `ASTRA_OFFICE_VERSION`); `session stop` and `open` again to change it.
 *  - Access: the socket lives in a folder that only this user can enter, and a client must send the token in the state file (mode 0600).
 */
import * as crypto from 'crypto';
import * as fs from 'fs';
import * as net from 'net';
import * as os from 'os';
import * as path from 'path';
import { spawn } from 'child_process';
import { CLI_NAME, CLI_VERSION, EXIT_OK, type GlobalOpts, print, printJson } from './output';
import { failWithCode, type KnownCliCode } from './errors';
import { hasHelpFlag, printCommandHelp, usage, usageVerbatim } from './usage';
import { readStdinText } from './io';
import { projectDefaults } from './config-cmd';
import { selfCommand } from './self-command';
import { allowedDirError } from './named-files';

const IDLE_MS_DEFAULT = 30 * 60 * 1000;
const START_WAIT_MS = 15_000;

interface DaemonState {
  pid: number;
  endpoint: string;
  token: string;
  version: string;
  startedAt: string;
  /** The temporary folder of the background program, under which it leaves large results. */
  tmp?: string;
}

/** The private folder of the daemon: its state file and, on a system with Unix sockets, its socket. */
export function sessionDir(): string {
  const override = process.env.ASTRA_SESSION_DIR;
  if (override) return path.resolve(override);
  // The folder that the system gives each user for this, when there is one: nobody else can put anything there.
  const runtime = process.env.XDG_RUNTIME_DIR;
  if (process.platform !== 'win32' && runtime && path.isAbsolute(runtime) && ownsPrivately(runtime)) return path.join(runtime, 'astra-session');
  const who = typeof process.getuid === 'function' ? String(process.getuid()) : os.userInfo().username.replace(/[^A-Za-z0-9_.-]/g, '_');
  return path.join(os.tmpdir(), `astra-session-${who}`);
}

/** Whether a path is a real folder (not a link) of this user that nobody else can enter. */
function ownsPrivately(dir: string): boolean {
  try {
    const st = fs.lstatSync(dir);
    return st.isDirectory() && (typeof process.getuid !== 'function' || st.uid === process.getuid()) && (st.mode & 0o077) === 0;
  } catch {
    return false;
  }
}

/**
 * Whether the session folder is there, once it is known to be this user's own. The folder is in the temporary folder of the computer, so
 * another account can make it first and answer in the place of the background program: such a folder is refused, never read.
 */
function sessionFolderIsMine(dir: string): boolean {
  if (process.platform === 'win32') return fs.existsSync(dir); // the temporary folder of Windows is each user's own
  let st: fs.Stats;
  try {
    st = fs.lstatSync(dir);
  } catch {
    return false;
  }
  if (ownsPrivately(dir)) return true;
  const why = st.isSymbolicLink() ? 'is a link' : !st.isDirectory() ? 'is not a folder' : typeof process.getuid === 'function' && st.uid !== process.getuid() ? 'belongs to another user' : 'can be entered by others';
  throw Object.assign(new Error(`the session folder "${dir}" ${why}, so others can answer in place of ASTra`), {
    code: 'E_SANDBOX',
    remedy: `if it is yours, run \`chmod 700 "${dir}"\`; if not, delete it, or set ASTRA_SESSION_DIR to a folder of your own`,
  });
}

function ensureDir(dir: string): void {
  fs.mkdirSync(path.dirname(dir), { recursive: true });
  try {
    fs.mkdirSync(dir, { mode: 0o700 });
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code !== 'EEXIST') throw err;
  }
  sessionFolderIsMine(dir);
}

const statePath = (dir: string): string => path.join(dir, 'state.json');

function readState(dir: string): DaemonState | undefined {
  try {
    const raw = JSON.parse(fs.readFileSync(statePath(dir), 'utf8')) as Partial<DaemonState>;
    return typeof raw.pid === 'number' && typeof raw.endpoint === 'string' && typeof raw.token === 'string' ? (raw as DaemonState) : undefined;
  } catch {
    return undefined;
  }
}

const endpointFor = (dir: string): string =>
  process.platform === 'win32' ? `\\\\.\\pipe\\astra-session-${crypto.createHash('sha256').update(dir).digest('hex').slice(0, 24)}` : path.join(dir, 'd.sock');

/** The arguments of the hidden `--session-daemon <dir> [--idle-ms <n>]` start of the daemon, or `undefined` for any other command line. */
export function sessionDaemonRequested(argv: readonly string[]): { dir: string; idleMs: number } | undefined {
  if (argv[0] !== '--session-daemon' || !argv[1]) return undefined;
  const i = argv.indexOf('--idle-ms');
  const idle = i > 0 ? Number(argv[i + 1]) : NaN;
  return { dir: path.resolve(argv[1]), idleMs: Number.isFinite(idle) && idle > 0 ? idle : (Number(process.env.ASTRA_SESSION_IDLE_MS) || IDLE_MS_DEFAULT) };
}

// ── The daemon ──────────────────────────────────────────────────────────────

/** Runs the session daemon until it is stopped or idle. Resolves with the exit code. */
export async function runSessionDaemon(dir: string, idleMs: number): Promise<number> {
  const server = await import('@attentionform/astra-mcp-server/serve');
  ensureDir(dir);
  const lock = path.join(dir, 'daemon.lock');
  try {
    fs.writeFileSync(lock, String(process.pid), { flag: 'wx', mode: 0o600 });
  } catch {
    const holder = Number(fs.readFileSync(lock, 'utf8'));
    if (holder !== process.pid && pidAlive(holder)) return 0; // another daemon won the race
    fs.writeFileSync(lock, String(process.pid), { mode: 0o600 });
  }
  const endpoint = endpointFor(dir);
  if (process.platform !== 'win32') fs.rmSync(endpoint, { force: true });
  const token = crypto.randomBytes(24).toString('hex');
  const store = server.createMcpSessionStore();
  let connections = 0;
  let lastActivity = Date.now();
  let stopping = false;

  // The folders of each open session: the ones that its client named. A session keeps them for its own steps and no other session gets them.
  const sessionRoots = new Map<string, readonly string[]>();
  const net1 = net.createServer((conn) => {
    connections += 1;
    lastActivity = Date.now();
    conn.on('close', () => {
      connections -= 1;
      lastActivity = Date.now();
    });
    conn.on('error', () => undefined);
    conn.once('data', (first: Buffer) => {
      const nl = first.indexOf(0x0a);
      const head = (nl === -1 ? first : first.subarray(0, nl)).toString('utf8');
      let hello: { token?: unknown; allowDir?: unknown; stop?: unknown; force?: unknown } = {};
      try {
        hello = JSON.parse(head) as typeof hello;
      } catch {
        /* refused below */
      }
      const given = typeof hello.token === 'string' ? Buffer.from(hello.token) : Buffer.alloc(0);
      if (given.length !== token.length || !crypto.timingSafeEqual(given, Buffer.from(token))) {
        conn.end(`${JSON.stringify({ type: 'error', code: 'E_SANDBOX', message: 'The token is wrong.' })}\n`);
        return;
      }
      if ((hello as { list?: unknown }).list === true) {
        conn.end(`${JSON.stringify({ type: 'sessions', ids: store.ids() })}\n`);
        return;
      }
      if (hello.stop === true) {
        const open = store.size();
        if (open > 0 && hello.force !== true) {
          conn.end(`${JSON.stringify({ type: 'refused', sessions: open })}\n`);
          return;
        }
        stopping = true;
        conn.end(`${JSON.stringify({ type: 'stopping', sessions: open })}\n`);
        return;
      }
      // The folders of this client are for its requests only: they are not added to the process, so a later client never inherits them.
      const dirs = Array.isArray(hello.allowDir) ? (hello.allowDir as unknown[]).filter((d): d is string => typeof d === 'string' && path.isAbsolute(d)) : [];
      const rest = nl === -1 ? Buffer.alloc(0) : first.subarray(nl + 1);
      if (rest.length > 0) conn.unshift(rest);
      void server.runWorker({ input: conn, output: conn, store, keepSessions: true, extraRoots: dirs, sessionRoots });
    });
  });
  await new Promise<void>((resolve, reject) => {
    net1.once('error', reject);
    net1.listen(endpoint, () => resolve());
  });
  if (process.platform !== 'win32') fs.chmodSync(endpoint, 0o600);
  const state: DaemonState = { pid: process.pid, endpoint, token, version: CLI_VERSION, startedAt: new Date().toISOString(), tmp: os.tmpdir() };
  fs.writeFileSync(statePath(dir), JSON.stringify(state), { mode: 0o600 });

  const cleanup = (): void => {
    try {
      const current = readState(dir);
      if (current?.pid === process.pid) fs.rmSync(statePath(dir), { force: true });
      if (process.platform !== 'win32') fs.rmSync(endpoint, { force: true });
      fs.rmSync(lock, { force: true });
    } catch {
      /* best effort */
    }
  };
  await new Promise<void>((resolve) => {
    const tick = setInterval(() => {
      if (stopping || (connections === 0 && store.size() === 0 && Date.now() - lastActivity > idleMs)) {
        clearInterval(tick);
        resolve();
      }
    }, 250);
    for (const sig of ['SIGTERM', 'SIGINT'] as const) process.once(sig, () => { stopping = true; });
  });
  net1.close();
  try {
    store.clear();
  } catch {
    /* dropped with the process */
  }
  cleanup();
  return 0;
}

function pidAlive(pid: number): boolean {
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    return (err as NodeJS.ErrnoException).code === 'EPERM';
  }
}

// ── The client ──────────────────────────────────────────────────────────────

/** One line-based exchange with the daemon: handshake, then optional requests, each answered by its id. */
function exchange(state: DaemonState, hello: Record<string, unknown>, requests: Array<{ id: string; method: string; params: Record<string, unknown>; timeoutMs?: number }>, waitMs: number): Promise<Array<Record<string, unknown>>> {
  return new Promise((resolve, reject) => {
    const conn = net.createConnection(state.endpoint);
    let buf = '';
    const lines: Array<Record<string, unknown>> = [];
    let sent = false;
    const timer = setTimeout(() => {
      conn.destroy();
      reject(Object.assign(new Error('the session daemon did not answer in time'), { code: 'ETIMEDOUT' }));
    }, waitMs);
    const finish = (): void => {
      clearTimeout(timer);
      conn.destroy();
      resolve(lines);
    };
    conn.on('error', (err) => {
      clearTimeout(timer);
      reject(err);
    });
    conn.on('close', () => {
      clearTimeout(timer);
      resolve(lines);
    });
    conn.write(`${JSON.stringify({ token: state.token, ...hello })}\n`);
    conn.on('data', (chunk: Buffer) => {
      buf += chunk.toString('utf8');
      let nl: number;
      while ((nl = buf.indexOf('\n')) >= 0) {
        const line = buf.slice(0, nl);
        buf = buf.slice(nl + 1);
        if (!line.trim()) continue;
        const msg = JSON.parse(line) as Record<string, unknown>;
        lines.push(msg);
        if (msg.type === 'error' || msg.type === 'refused' || msg.type === 'stopping') return finish();
        if (msg.type === 'ready' && !sent) {
          sent = true;
          if (requests.length === 0) return finish();
          for (const r of requests) conn.write(`${JSON.stringify(r)}\n`);
        }
        if (msg.type === 'response' && requests.every((r) => lines.some((l) => l.type === 'response' && l.id === r.id))) return finish();
      }
    });
  });
}

async function alive(state: DaemonState): Promise<boolean> {
  if (!pidAlive(state.pid)) return false;
  try {
    const r = await exchange(state, {}, [{ id: 'ping', method: 'ping', params: {} }], 3000);
    return r.some((l) => l.type === 'response' && l.ok === true);
  } catch {
    return false;
  }
}

async function startDaemon(dir: string): Promise<DaemonState> {
  // A socket has a short limit on the length of its path, and past it the program cannot listen.
  if (process.platform !== 'win32' && Buffer.byteLength(endpointFor(dir)) > 100) {
    throw Object.assign(new Error(`the session folder "${dir}" has too long a path for a local socket`), { code: 'E_IO', remedy: 'set ASTRA_SESSION_DIR to a folder with a short path, such as ~/.astra-session' });
  }
  ensureDir(dir);
  const stale = readState(dir);
  if (stale) {
    fs.rmSync(statePath(dir), { force: true });
    if (process.platform !== 'win32') fs.rmSync(endpointFor(dir), { force: true });
  }
  const [cmd, ...head] = selfCommand();
  const child = spawn(cmd, [...head, '--session-daemon', dir], { detached: true, stdio: 'ignore', windowsHide: true, env: process.env });
  child.unref();
  const deadline = Date.now() + START_WAIT_MS;
  while (Date.now() < deadline) {
    const state = readState(dir);
    if (state && (await alive(state))) return state;
    await new Promise((r) => setTimeout(r, 100));
  }
  throw Object.assign(new Error('the session daemon did not start'), { code: 'E_IO' });
}

/** The running daemon, started first when `start` is true; `undefined` when none runs and `start` is false. */
async function daemon(start: boolean): Promise<DaemonState | undefined> {
  const dir = sessionDir();
  // A state that names another place than this folder was not written by the background program.
  const state = sessionFolderIsMine(dir) ? readState(dir) : undefined;
  if (state && state.endpoint === endpointFor(dir) && (await alive(state))) return state;
  return start ? startDaemon(dir) : undefined;
}

async function request(state: DaemonState, allowDir: string[], method: string, params: Record<string, unknown>): Promise<Record<string, unknown>> {
  const replies = await exchange(state, allowDir.length > 0 ? { allowDir } : {}, [{ id: '1', method, params }], 10 * 60 * 1000);
  const response = replies.find((l) => l.type === 'response' && l.id === '1');
  if (!response) {
    const err = replies.find((l) => l.type === 'error');
    throw new Error(typeof err?.message === 'string' ? err.message : 'the session daemon closed the connection without an answer');
  }
  return withSpilledResult(response, state.tmp ?? os.tmpdir());
}

/** A result over the worker's inline limit (4 MiB) comes as a file: read it into `result` and delete it, so every command sees the result inline. */
export function withSpilledResult(response: Record<string, unknown>, tmpDir: string): Record<string, unknown> {
  if (response.ok !== true || typeof response.resultPath !== 'string') return response;
  const file = response.resultPath;
  // Only a file that the background program made: in its own private folder, in its temporary folder. Any other path is not read, and not
  // deleted.
  const real = (dir: string) => {
    try {
      return fs.realpathSync(dir);
    } catch {
      return path.resolve(dir);
    }
  };
  const isPlainFile = () => {
    try {
      return fs.lstatSync(file).isFile();
    } catch {
      return true; // a file that is gone is reported by the read below
    }
  };
  if (real(path.dirname(path.dirname(file))) !== real(tmpDir) || !path.basename(path.dirname(file)).startsWith('astra-worker-') || !isPlainFile() || (process.platform !== 'win32' && !ownsPrivately(path.dirname(file)))) {
    return { type: 'response', id: response.id, ok: false, error: { code: 'E_SANDBOX', message: 'the session answered with a file outside its own folder, which was not read', remedy: 'stop the session with `astra session stop` and open the document again' } };
  }
  try {
    const result: unknown = JSON.parse(fs.readFileSync(file, 'utf8'));
    const { resultPath: _file, bytes: _bytes, ...rest } = response;
    void _file;
    void _bytes;
    return { ...rest, result };
  } catch (err) {
    return { type: 'response', id: response.id, ok: false, error: { code: 'E_IO', message: `the result was too large to send inline and its file ${path.basename(file)} could not be read: ${err instanceof Error ? err.message : String(err)}`, remedy: 'repeat the command; for a large document, ask for less (a page of inspect_document, a narrower search)' } };
  } finally {
    try {
      fs.unlinkSync(file);
    } catch {
      /* already gone */
    }
  }
}

const NO_SESSION_TOOLS = new Set(['open_document', 'new_document', 'describe_operation']);

function lostMessage(): { message: string; remedy: string } {
  return {
    message: 'no session daemon is running (it was stopped, or it crashed). The documents that were open in it, and their unsaved edits, are gone',
    remedy: `reopen the document with \`${CLI_NAME} session open <docx>\` and redo the edits that were not saved`,
  };
}

/** Prints the answer of a tool; returns the exit code. */
function report(out: GlobalOpts, command: string, response: Record<string, unknown>): number {
  if (response.ok === true) {
    const result = response.result as Record<string, unknown>;
    if (out.json) printJson(out, { ok: true, command: 'session', action: command, result });
    else process.stdout.write(`${JSON.stringify(result)}\n`);
    return EXIT_OK;
  }
  const error = (response.error ?? {}) as { code?: string; message?: string; remedy?: string };
  const sessionGone = /Unknown session|E_SESSION|expired|was closed/i.test(`${error.code} ${error.message}`);
  return failWithCode(
    out,
    error.message ?? 'the tool failed',
    (error.code ?? 'E_IO') as KnownCliCode,
    undefined,
    error.remedy ?? (sessionGone ? `reopen the document with \`${CLI_NAME} session open <docx>\`` : undefined),
  );
}

async function parseJsonArg(raw: string | undefined): Promise<Record<string, unknown> | string> {
  if (raw === undefined) return {};
  const text = raw === '-' ? await readStdinText() : raw;
  try {
    const value = JSON.parse(text) as unknown;
    if (typeof value === 'object' && value !== null && !Array.isArray(value)) return value as Record<string, unknown>;
    return 'the parameters must be a JSON object';
  } catch (err) {
    return `the parameters are not valid JSON: ${err instanceof Error ? err.message : String(err)}`;
  }
}

export async function cmdSession(out: GlobalOpts, args: string[]): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'session');
  const [sub, ...rest] = args;
  const flags: { allowDir: string[]; author?: string; allowMacros: boolean; stripMacros: boolean; force: boolean; outPath?: string } = { allowDir: [], allowMacros: false, stripMacros: false, force: false };
  const positional: string[] = [];
  for (let i = 0; i < rest.length; i++) {
    const a = rest[i];
    const value = (name: string): string | undefined => (a === name ? rest[++i] : a.startsWith(`${name}=`) ? a.slice(name.length + 1) : undefined);
    if (a === '--allowed-dir' || a.startsWith('--allowed-dir=')) {
      const v = value('--allowed-dir');
      if (!v) return usage(out, 'session --allowed-dir requires a folder');
      const badFolder = allowedDirError('session', [v]);
      if (badFolder !== undefined) return usage(out, badFolder);
      flags.allowDir.push(path.resolve(v));
    } else if (a === '--author' || a.startsWith('--author=')) {
      const v = value('--author');
      if (!v) return usage(out, 'session --author requires a name');
      flags.author = v;
    } else if (a === '--out' || a.startsWith('--out=')) {
      const v = value('--out');
      if (!v) return usage(out, 'session --out requires a path');
      flags.outPath = path.resolve(v);
    } else if (a === '--allow-macros') flags.allowMacros = true;
    else if (a === '--strip-macros') flags.stripMacros = true;
    else if (a === '--force') flags.force = true;
    else if (a === '-' || !a.startsWith('--')) positional.push(a);
    else return usage(out, `session: unknown flag "${a}"`);
  }

  try {
    if (sub === 'open') {
      const project = projectDefaults();
      flags.author = project.take('author', flags.author);
      project.note();
    }
    switch (sub) {
      case 'open': {
        if (positional.length !== 1) return usage(out, 'session open takes one <docx>');
        const file = path.resolve(positional[0]);
        const state = await daemon(true);
        const response = await request(state as DaemonState, [path.dirname(file), ...flags.allowDir], 'open_document', {
          path: file,
          ...(flags.author !== undefined ? { author: flags.author } : {}),
          ...(flags.allowMacros ? { allowMacros: true } : {}),
          ...(flags.stripMacros ? { stripMacros: true } : {}),
        });
        if (response.ok === true && !out.json) {
          const result = response.result as { sessionId?: string; revision?: number; validation?: { status?: string } };
          print(out, `SESSION ${result.sessionId} revision=${result.revision} validation=${result.validation?.status ?? 'unknown'}`);
          return EXIT_OK;
        }
        return report(out, 'open', response);
      }
      case 'batch': {
        if (positional.length !== 2) return usage(out, 'session batch takes <sessionId> <ops.json|->');
        const raw = positional[1] === '-' ? await readStdinText() : fs.readFileSync(positional[1], 'utf8');
        let parsed: unknown;
        try {
          parsed = JSON.parse(raw);
        } catch (err) {
          return usage(out, `session batch: the operations are not valid JSON: ${err instanceof Error ? err.message : String(err)}`);
        }
        const params = Array.isArray(parsed) ? { operations: parsed } : (parsed as Record<string, unknown>);
        return await callTool(out, 'batch', 'execute_batch', { sessionId: positional[0], ...params }, flags.allowDir);
      }
      case 'save': {
        if (positional.length !== 1) return usage(out, 'session save takes <sessionId>');
        return await callTool(out, 'save', 'save_document', { sessionId: positional[0], ...(flags.outPath ? { outPath: flags.outPath } : {}), ...(flags.author ? { author: flags.author } : {}) }, flags.allowDir);
      }
      case 'close': {
        if (positional.length !== 1) return usage(out, 'session close takes <sessionId>');
        return await callTool(out, 'close', 'close_document', { sessionId: positional[0] }, flags.allowDir);
      }
      case 'call': {
        const hasId = positional[0] !== undefined && /^sess_/.test(positional[0]);
        const sessionId = hasId ? positional[0] : undefined;
        const tool = hasId ? positional[1] : positional[0];
        const raw = hasId ? positional[2] : positional[1];
        // Checked before the daemon is asked, so a slip in a name is not answered with "the documents are gone".
        const names = (await import('@attentionform/astra-mcp-server/serve')).workerToolNames();
        if (!tool || !names.includes(tool)) {
          const wrong = tool ? `no tool '${tool}'` : 'session call takes [<sessionId>] <tool> [<json params>|-]';
          return usageVerbatim(out, `session call: ${wrong}`, `Tools: ${names.join(', ')}`);
        }
        const params = await parseJsonArg(raw);
        if (typeof params === 'string') return usage(out, `session call: ${params}`);
        if (sessionId !== undefined && !NO_SESSION_TOOLS.has(tool) && params.sessionId === undefined) params.sessionId = sessionId;
        return await callTool(out, 'call', tool, params, flags.allowDir);
      }
      case 'status': {
        const state = await daemon(false);
        if (!state) {
          print(out, 'SESSION-DAEMON not running');
          printJson(out, { ok: true, command: 'session', running: false });
          return EXIT_OK;
        }
        const listed = (await exchange(state, { list: true }, [], 5000)).find((l) => l.type === 'sessions');
        const sessions = Array.isArray(listed?.ids) ? (listed.ids as string[]) : [];
        print(out, `SESSION-DAEMON running pid=${state.pid} since ${state.startedAt} (version ${state.version}), ${sessions.length} open`);
        for (const id of sessions) print(out, `  ${id}`);
        printJson(out, { ok: true, command: 'session', running: true, pid: state.pid, startedAt: state.startedAt, version: state.version, sessions });
        return EXIT_OK;
      }
      case 'stop': {
        const state = await daemon(false);
        if (!state) {
          print(out, 'SESSION-DAEMON not running');
          printJson(out, { ok: true, command: 'session', stopped: false, running: false });
          return EXIT_OK;
        }
        const replies = await exchange(state, { stop: true, ...(flags.force ? { force: true } : {}) }, [], 5000);
        const refused = replies.find((l) => l.type === 'refused');
        if (refused) {
          return failWithCode(out, `${String(refused.sessions)} session${refused.sessions === 1 ? ' is' : 's are'} still open; stopping would lose their unsaved edits`, 'E_CONFLICT', undefined, `save and close them (\`${CLI_NAME} session save <sessionId>\`, \`${CLI_NAME} session close <sessionId>\`), or run \`${CLI_NAME} session stop --force\` to drop them`);
        }
        // Wait until the daemon has gone, so that a `session open` right after this starts a new one and not the one that is closing.
        for (let i = 0; i < 100 && pidAlive(state.pid); i++) await new Promise((r) => setTimeout(r, 50));
        print(out, 'SESSION-DAEMON stopped');
        printJson(out, { ok: true, command: 'session', stopped: true });
        return EXIT_OK;
      }
      default:
        return usage(out, 'session needs a subcommand: open, batch, save, close, call, status or stop');
    }
  } catch (err: unknown) {
    const code = (err as NodeJS.ErrnoException).code;
    if (code === 'ENOENT' || code === 'ECONNREFUSED' || code === 'ECONNRESET' || code === 'EPIPE') {
      const lost = lostMessage();
      return failWithCode(out, lost.message, 'E_NOT_FOUND', undefined, lost.remedy);
    }
    // A refusal that says what to do keeps its own code and advice.
    const own = err as { code?: string; remedy?: string };
    const coded = own.code === 'E_SANDBOX' || own.code === 'E_IO' ? own.code : 'E_IO';
    return failWithCode(out, err instanceof Error ? err.message : String(err), coded, undefined, own.remedy ?? 'run `astra session status`; if it is not running, open the document again');
  }
}

async function callTool(out: GlobalOpts, label: string, tool: string, params: Record<string, unknown>, allowDir: string[]): Promise<number> {
  // A tool that needs no open document starts the daemon, as `session open` does.
  const state = await daemon(NO_SESSION_TOOLS.has(tool));
  if (!state) {
    const lost = lostMessage();
    return failWithCode(out, lost.message, 'E_NOT_FOUND', undefined, lost.remedy);
  }
  return report(out, label, await request(state, allowDir, tool, params));
}
