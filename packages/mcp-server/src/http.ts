/**
 * HTTP server mode (row 50): the MCP tools over HTTP for a web or mobile client, with the safeguards a server needs from the start.
 *
 * The documents of a client live in a private folder of the server, one folder for each session, and a client names files in it only by a plain
 * file name. A client never gives a path of the server, and the server never reports one. Authentication is required (a bearer token), every
 * request is limited in size, time and number, and nothing is loaded from the network unless the operator allows it.
 *
 * Routes (JSON in and out, except where a file is named):
 *   GET    /healthz                              no token; `{ok:true}`
 *   GET    /v1/tools                             the tool names
 *   POST   /v1/documents                         the body is a .docx; opens it; the reply is the `open_document` result (with `sessionId`)
 *   POST   /v1/tools/<tool>                      the body is the JSON parameters of the MCP tool; the reply is its result
 *   GET    /v1/documents/<sessionId>/file        saves and returns the document
 *   PUT    /v1/documents/<sessionId>/files/<name>   uploads a file (an image for an operation, a style guide) into the session folder
 *   GET    /v1/documents/<sessionId>/files/<name>   downloads a file that a tool wrote (an export, a render)
 *   DELETE /v1/documents/<sessionId>             closes the session and deletes its folder
 *
 * Hosting this for other people is a competing offering under LICENSING.md and needs its own licence.
 */
import * as crypto from 'crypto';
import * as fs from 'fs';
import * as http from 'http';
import type { AddressInfo } from 'net';
import * as os from 'os';
import * as path from 'path';
import { createMcpSessionStore, type McpSessionStore } from '@attentionform/astra-engine/internal/tool-layer/lib/session-store';
import { toolTable, describeValidationFailure, type Tool } from '@attentionform/astra-engine/internal/tool-layer/tool-table';

export interface HttpServerOptions {
  /** The bearer token that every request (but `/healthz`) must carry. At least 24 characters. */
  token: string;
  /** The address to listen on. The default is `127.0.0.1`: other hosts need a choice, and a TLS proxy in front. */
  host?: string;
  /** The port. `0` picks a free one. The default is 8787. */
  port?: number;
  /** The folder that holds the session folders. A new private folder in the system temporary folder when omitted. */
  workDir?: string;
  /** The largest uploaded document or file, in bytes. The default is 25 MiB. */
  maxUploadBytes?: number;
  /** The largest JSON body, in bytes. The default is 8 MiB. */
  maxJsonBytes?: number;
  /** How long a request may run, in milliseconds. The default is 120,000. */
  requestTimeoutMs?: number;
  /** Requests that run at once; the others get 503 with `Retry-After`. The default is 8. */
  maxConcurrent?: number;
  /** Open sessions; a further document gets 429. The default is 32. */
  maxSessions?: number;
  /** A session with no request for this long is closed and its folder deleted. The default is 15 minutes. */
  sessionIdleMs?: number;
  /** The most bytes a session folder may hold. The default is 200 MiB. */
  maxSessionBytes?: number;
  /** Allow `allowNetworkReferences: true`, which lets a renderer load what the document names on the network. The default is no. */
  allowNetworkReferences?: boolean;
  /** One origin that browsers may call from (CORS). Without it no cross-origin call is allowed. */
  corsOrigin?: string;
  store?: McpSessionStore;
}

export interface RunningHttpServer {
  host: string;
  port: number;
  /** Stops listening, closes every session and deletes the session folders (and the work folder when the server made it). */
  close(): Promise<void>;
}

interface SessionInfo {
  dir: string;
  lastUse: number;
  /** The requests of one session run one after the other. */
  tail: Promise<unknown>;
}

const DOCUMENT_NAME = 'document.docx';
const FILE_NAME = /^[A-Za-z0-9][A-Za-z0-9._-]{0,99}$/;
/** Tools that read a file of the server by path. A client opens a document by uploading it. */
const NOT_OVER_HTTP = new Set(['open_document', 'import_document']);
/** Parameters that name a file to write: a plain file name, written in the session folder. */
const OUTPUT_NAME_KEYS = ['outPath', 'outputDir'] as const;
/** Parameters that name a folder or file of the server: never accepted from a client. */
const REFUSED_KEYS = ['allowedDir', 'path', 'filePath', 'inPath'] as const;

const STATUS_BY_CODE: Record<string, number> = {
  E_VALIDATION: 400,
  E_SANDBOX: 403,
  E_NOT_FOUND: 404,
  E_SESSION: 404,
  E_STATE: 409,
  E_CONFLICT: 409,
  E_LIMIT: 413,
  E_QUOTA: 429,
  E_BUSY: 503,
  E_TIMEOUT: 504,
};

class HttpError extends Error {
  /** `extra` goes into the JSON body; `headers` into the answer's headers. */
  constructor(readonly status: number, readonly code: string, message: string, readonly remedy?: string, readonly extra?: Record<string, unknown>, readonly headers?: Record<string, string>) {
    super(message);
  }
}

const isRecord = (v: unknown): v is Record<string, unknown> => typeof v === 'object' && v !== null && !Array.isArray(v);

function sameToken(given: string, expected: string): boolean {
  const a = crypto.createHash('sha256').update(given).digest();
  const b = crypto.createHash('sha256').update(expected).digest();
  return crypto.timingSafeEqual(a, b);
}

function dirSize(dir: string): number {
  let total = 0;
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) total += dirSize(full);
    else if (entry.isFile()) total += fs.statSync(full).size;
  }
  return total;
}

/** Reads a body of at most `limit` bytes. A longer one is refused as soon as it is known, without reading the rest. */
/**
 * The rest of a body that is refused is read and dropped, so the client is still sending when the 413 answer arrives
 * and reads it; closing at once would reset the connection and lose the answer. The answer closes the connection,
 * and a client that keeps sending is cut off after `DRAIN_MS`.
 */
const DRAIN_MS = 5_000;
/** How long wrong tokens from one address are counted: ten in this window and the address waits until it ends. */
const AUTH_WINDOW_MS = 60_000;
function drain(req: http.IncomingMessage): void {
  req.removeAllListeners('data');
  req.on('data', () => undefined);
  req.resume();
  setTimeout(() => req.destroy(), DRAIN_MS).unref();
}

function readBody(req: http.IncomingMessage, limit: number): Promise<Buffer> {
  return new Promise((resolve, reject) => {
    const declared = Number(req.headers['content-length']);
    if (Number.isFinite(declared) && declared > limit) {
      drain(req);
      reject(new HttpError(413, 'E_LIMIT', `The body is ${declared} bytes; the limit is ${limit}.`, 'Send a smaller body.', undefined, { Connection: 'close' }));
      return;
    }
    const chunks: Buffer[] = [];
    let size = 0;
    req.on('data', (chunk: Buffer) => {
      size += chunk.length;
      if (size > limit) {
        drain(req);
        reject(new HttpError(413, 'E_LIMIT', `The body is longer than the limit of ${limit} bytes.`, 'Send a smaller body.', undefined, { Connection: 'close' }));
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => resolve(Buffer.concat(chunks)));
    req.on('error', reject);
  });
}

function checkName(name: string, what: string): string {
  if (!FILE_NAME.test(name) || name === DOCUMENT_NAME) {
    throw new HttpError(400, 'E_VALIDATION', `${what} must be a plain file name (letters, digits, '.', '_' or '-', at most 100 characters), not a path.`, `Use a name such as "export.pdf".`);
  }
  return name;
}

export async function startHttpServer(options: HttpServerOptions): Promise<RunningHttpServer> {
  if (typeof options.token !== 'string' || options.token.length < 24) {
    throw new Error('The server needs a token of at least 24 characters. Make one with: openssl rand -hex 32');
  }
  const host = options.host ?? '127.0.0.1';
  const maxUpload = options.maxUploadBytes ?? 25 * 1024 * 1024;
  const maxJson = options.maxJsonBytes ?? 8 * 1024 * 1024;
  const timeoutMs = options.requestTimeoutMs ?? 120_000;
  const maxConcurrent = options.maxConcurrent ?? 8;
  const maxSessions = options.maxSessions ?? 32;
  const idleMs = options.sessionIdleMs ?? 15 * 60 * 1000;
  const maxSessionBytes = options.maxSessionBytes ?? 200 * 1024 * 1024;
  const madeWorkDir = options.workDir === undefined;
  const workRoot = options.workDir ? path.resolve(options.workDir) : fs.mkdtempSync(path.join(os.tmpdir(), 'astra-http-'));
  fs.mkdirSync(workRoot, { recursive: true, mode: 0o700 });
  if (process.platform !== 'win32') {
    try {
      fs.chmodSync(workRoot, 0o700);
    } catch (err) {
      // A folder that another user made (a container mount) cannot be changed; it is fine only if nobody but its owner can enter it.
      if ((fs.statSync(workRoot).mode & 0o077) !== 0) {
        throw new Error(`The work folder ${workRoot} can be entered by other users and cannot be made private (${(err as Error).message}). Use a folder that only this user owns, mode 0700.`);
      }
    }
  }
  const realRoot = fs.realpathSync(workRoot);
  // The tools check every path against the allowed folders; the work folder is the only one the server adds.
  const current = (process.env.ASTRA_EXTRA_DOC_ROOTS || '').split(path.delimiter).filter(Boolean);
  process.env.ASTRA_EXTRA_DOC_ROOTS = [...new Set([...current, realRoot])].join(path.delimiter);

  // One document for each session, so the store holds as many as the sessions (its default is 10, which would close the documents of
  // idle sessions once more than 10 are open), and room for each to reach the upload limit.
  const store = options.store ?? createMcpSessionStore({ maxDocs: maxSessions, maxBytes: Math.max(200 * 1024 * 1024, maxSessions * maxUpload), idleMs: Math.max(idleMs, 30 * 60 * 1000), limitHint: 'start the server with a higher --max-sessions' });
  const tools = toolTable();
  const sessions = new Map<string, SessionInfo>();
  const failures = new Map<string, { count: number; since: number }>();
  let active = 0;

  const sessionOf = (id: unknown): SessionInfo => {
    const info = typeof id === 'string' ? sessions.get(id) : undefined;
    if (!info) throw new HttpError(404, 'E_SESSION', `Unknown session "${String(id)}" (expired or never opened).`, 'Upload the document again with POST /v1/documents.');
    info.lastUse = Date.now();
    return info;
  };

  /** Runs `work` after the earlier work of the same session. */
  const inSession = <T>(info: SessionInfo, work: () => Promise<T>): Promise<T> => {
    const mine = info.tail.then(work, work);
    info.tail = mine.catch(() => undefined);
    return mine;
  };

  const withTimeout = <T>(work: Promise<T>): Promise<T> =>
    new Promise<T>((resolve, reject) => {
      const timer = setTimeout(
        () => reject(new HttpError(504, 'E_TIMEOUT', `The request did not finish within ${timeoutMs} ms.`, 'The work may still complete: read the document again before you repeat an edit.', { maybeApplied: true })),
        timeoutMs,
      );
      work.then(
        (v) => { clearTimeout(timer); resolve(v); },
        (e) => { clearTimeout(timer); reject(e); },
      );
    });

  const forget = async (id: string): Promise<void> => {
    const info = sessions.get(id);
    if (!info) return;
    sessions.delete(id);
    await info.tail.catch(() => undefined);
    try {
      await tools['close_document'].handler(store, { sessionId: id });
    } catch {
      /* closed below with the folder */
    }
    fs.rmSync(info.dir, { recursive: true, force: true });
  };

  const reaper = setInterval(() => {
    const now = Date.now();
    for (const [id, info] of sessions) if (now - info.lastUse > idleMs) void forget(id);
    // A wrong-token count lasts a minute; drop the old ones, or a server open to many addresses keeps them all.
    for (const [address, entry] of failures) if (now - entry.since >= AUTH_WINDOW_MS) failures.delete(address);
  }, Math.max(1000, Math.min(idleMs / 4, 30_000)));
  reaper.unref();

  /** Rewrites what a client gave for a tool into what the tool needs, or refuses it. */
  const prepare = (name: string, params: Record<string, unknown>, info: SessionInfo | undefined): Record<string, unknown> => {
    const out: Record<string, unknown> = { ...params };
    for (const key of REFUSED_KEYS) {
      if (out[key] !== undefined) throw new HttpError(403, 'E_SANDBOX', `The parameter "${key}" names a place on the server and is not accepted over HTTP.`, key === 'path' ? 'Open a document by uploading it with POST /v1/documents.' : 'Upload the file with PUT /v1/documents/<sessionId>/files/<name> and leave this parameter out.');
    }
    if (out['allowNetworkReferences'] === true && !options.allowNetworkReferences) {
      throw new HttpError(403, 'E_SANDBOX', 'This server does not allow loading content from the network while it renders.', 'Leave allowNetworkReferences out.');
    }
    const guide = out['styleGuide'];
    if (guide !== undefined && !(typeof guide === 'string' && /^[A-Za-z][A-Za-z0-9_-]{0,63}$/.test(guide))) {
      throw new HttpError(400, 'E_VALIDATION', 'styleGuide must be the name of a built-in guide over HTTP.', 'Use a name such as "legal".');
    }
    const dir = info?.dir ?? workRoot;
    for (const key of OUTPUT_NAME_KEYS) {
      const value = out[key];
      if (value === undefined) continue;
      if (typeof value !== 'string') throw new HttpError(400, 'E_VALIDATION', `${key} must be a file name.`);
      const file = checkName(value, key);
      if (!info) throw new HttpError(400, 'E_VALIDATION', `${key} needs a document session.`, 'Open a document first.');
      out[key] = path.join(dir, file);
    }
    if (info && (name === 'execute_batch' || name === 'compose_document')) out['allowedDir'] = info.dir;
    // The page images go into the session's own folder, named flat, so each one downloads with GET .../files/<name>
    // and the result names no folder of the server.
    if (name === 'visual_inspect' && info) {
      if (params['outputDir'] !== undefined) {
        throw new HttpError(400, 'E_VALIDATION', 'outputDir is not taken over HTTP: the page images are written to the session.', 'Leave outputDir out; download each image named in the result with GET /v1/documents/<sessionId>/files/<name>.');
      }
      out['outputDir'] = info.dir;
    }
    return out;
  };

  /** The text of a result with the server's folders taken out: a client sees file names, never paths. */
  const jsonText = (text: string): string => JSON.stringify(text).slice(1, -1);
  const escapeRegExp = (text: string): string => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  /** A session's own folder with its separator (`<root>/s-Ab12Cd/`): the random folder name is the server's, so it goes out with the root. */
  const sessionFolder = new RegExp(`${escapeRegExp(jsonText(realRoot + path.sep))}s-[A-Za-z0-9]+${escapeRegExp(jsonText(path.sep))}`, 'g');
  const prefixes = [...new Set([realRoot, workRoot])].map((root) => jsonText(root + path.sep));
  /** A session's folder named on its own (an output folder such as visual_inspect's outDir) is the session itself: ".". */
  const sessionFolderValue = new RegExp(`${escapeRegExp(jsonText(realRoot + path.sep))}s-[A-Za-z0-9]+(?=")`, 'g');
  const publish = (value: unknown): string =>
    prefixes.reduce((text, prefix) => text.split(prefix).join(''), JSON.stringify(value).replace(sessionFolder, '').replace(sessionFolderValue, '.'));

  const send = (res: http.ServerResponse, status: number, body: unknown, extraHeaders: Record<string, string> = {}): void => {
    const text = publish(body);
    res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8', 'Content-Length': Buffer.byteLength(text), ...extraHeaders });
    res.end(text);
  };

  const sendError = (res: http.ServerResponse, err: unknown): void => {
    if (err instanceof HttpError) {
      send(res, err.status, { ok: false, code: err.code, message: err.message, ...(err.remedy ? { remedy: err.remedy } : {}), ...(err.extra ?? {}) }, { ...(err.status === 503 ? { 'Retry-After': '1' } : {}), ...(err.headers ?? {}) });
      return;
    }
    const message = err instanceof Error ? err.message.split('\n')[0] : 'The request failed.';
    send(res, 500, { ok: false, code: 'E_INTERNAL', message });
  };

  /** Calls a tool and sends its result, with the status of its error code when it failed. */
  const callTool = async (res: http.ServerResponse, name: string, tool: Tool, params: Record<string, unknown>, info: SessionInfo | undefined): Promise<void> => {
    const parsed = tool.schema.safeParse(params);
    if (!parsed.success) {
      const why = describeValidationFailure(name, parsed.error.issues, params);
      throw new HttpError(400, 'E_VALIDATION', why.message, `${why.remedy} GET /v1/tools lists the tools.`);
    }
    const run = (): Promise<unknown> => tool.handler(store, parsed.data);
    const result = await withTimeout(info ? inSession(info, run) : run());
    if (info) {
      info.lastUse = Date.now();
      if (dirSize(info.dir) > maxSessionBytes) {
        const id = [...sessions].find(([, v]) => v === info)?.[0];
        if (id) await forget(id);
        throw new HttpError(413, 'E_LIMIT', `The session folder grew past ${maxSessionBytes} bytes; the session was closed.`, 'Open the document again and write fewer or smaller files.');
      }
    }
    if (isRecord(result) && result['ok'] === false) {
      const code = typeof result['code'] === 'string' ? result['code'] : 'E_FAILED';
      send(res, STATUS_BY_CODE[code] ?? 422, result);
      return;
    }
    // A document closed through the tool frees its slot and its folder at once, as DELETE does.
    if (info && name === 'close_document' && typeof parsed.data === 'object' && parsed.data !== null) {
      const id = (parsed.data as { sessionId?: unknown }).sessionId;
      if (typeof id === 'string') await forget(id);
    }
    send(res, 200, result);
  };

  /**
   * new_document over HTTP: the server makes the session and its folder and names the file, as an upload does;
   * the result's sessionId works with every tool and with GET /v1/documents/<sessionId>/file.
   */
  const newDocument = async (res: http.ServerResponse, tool: Tool, params: Record<string, unknown>): Promise<void> => {
    for (const key of ['sessionId', 'outPath'] as const) {
      if (params[key] !== undefined) {
        throw new HttpError(400, 'E_VALIDATION', `${key} is not taken by new_document over HTTP: the server keeps the new document in a session of its own.`, 'Leave it out; the result gives the sessionId, and GET /v1/documents/<sessionId>/file downloads the document.');
      }
    }
    if (sessions.size >= maxSessions) throw new HttpError(429, 'E_QUOTA', `The server holds ${sessions.size} open sessions, its limit.`, 'Close a session (DELETE /v1/documents/<sessionId>) or wait.');
    const prepared = prepare('new_document', params, undefined);
    const dir = fs.mkdtempSync(path.join(realRoot, 's-'));
    fs.chmodSync(dir, 0o700);
    try {
      const parsed = tool.schema.safeParse({ ...prepared, outPath: path.join(dir, DOCUMENT_NAME) });
      if (!parsed.success) {
        const why = describeValidationFailure('new_document', parsed.error.issues, params);
        throw new HttpError(400, 'E_VALIDATION', why.message, `${why.remedy} GET /v1/tools lists the tools.`);
      }
      const made = await withTimeout(tool.handler(store, parsed.data));
      if (isRecord(made) && made['ok'] === false) {
        fs.rmSync(dir, { recursive: true, force: true });
        const code = typeof made['code'] === 'string' ? made['code'] : 'E_FAILED';
        return send(res, STATUS_BY_CODE[code] ?? 422, made);
      }
      const sessionId = isRecord(made) ? String(made['sessionId']) : '';
      sessions.set(sessionId, { dir, lastUse: Date.now(), tail: Promise.resolve() });
      return send(res, 200, made);
    } catch (err) {
      fs.rmSync(dir, { recursive: true, force: true });
      throw err;
    }
  };

  const handle = async (req: http.IncomingMessage, res: http.ServerResponse): Promise<void> => {
    const url = new URL(req.url ?? '/', 'http://localhost');
    const method = req.method ?? 'GET';
    let parts: string[];
    try {
      parts = url.pathname.split('/').filter(Boolean).map((p) => decodeURIComponent(p));
    } catch {
      return sendError(res, new HttpError(400, 'E_VALIDATION', 'The URL path has a percent sign that is not followed by two hex digits.', 'Encode the file or document name as UTF-8 and percent-encode it.'));
    }

    if (method === 'GET' && url.pathname === '/healthz') return send(res, 200, { ok: true });

    const header = req.headers['authorization'];
    const given = typeof header === 'string' && header.startsWith('Bearer ') ? header.slice(7) : '';
    const address = req.socket.remoteAddress ?? 'unknown';
    const failed = failures.get(address);
    if (failed && Date.now() - failed.since < AUTH_WINDOW_MS && failed.count >= 10) {
      const wait = Math.max(1, Math.ceil((failed.since + AUTH_WINDOW_MS - Date.now()) / 1000));
      throw new HttpError(429, 'E_QUOTA', 'Too many requests with a wrong token.', `Wait ${wait} seconds.`, undefined, { 'Retry-After': String(wait) });
    }
    if (!given || !sameToken(given, options.token)) {
      const now = Date.now();
      const entry = failed && now - failed.since < AUTH_WINDOW_MS ? failed : { count: 0, since: now };
      entry.count += 1;
      failures.set(address, entry);
      res.setHeader('WWW-Authenticate', 'Bearer');
      throw new HttpError(401, 'E_AUTH', 'A valid bearer token is required.', 'Send the header "Authorization: Bearer <token>".');
    }
    failures.delete(address);

    if (active >= maxConcurrent) throw new HttpError(503, 'E_BUSY', 'The server is busy.', 'Try again in a moment.');
    active += 1;
    try {
      if (parts[0] !== 'v1') throw new HttpError(404, 'E_NOT_FOUND', 'No such route.');

      if (method === 'GET' && parts[1] === 'tools' && parts.length === 2) {
        return send(res, 200, { ok: true, tools: Object.keys(tools).filter((n) => !NOT_OVER_HTTP.has(n)) });
      }

      if (method === 'POST' && parts[1] === 'documents' && parts.length === 2) {
        if (sessions.size >= maxSessions) throw new HttpError(429, 'E_QUOTA', `The server holds ${sessions.size} open sessions, its limit.`, 'Close a session (DELETE /v1/documents/<sessionId>) or wait.');
        const bytes = await readBody(req, maxUpload);
        if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) throw new HttpError(400, 'E_VALIDATION', 'The body is not a .docx file (a ZIP archive).', 'Send the bytes of the document.');
        const dir = fs.mkdtempSync(path.join(realRoot, 's-'));
        fs.chmodSync(dir, 0o700);
        const file = path.join(dir, DOCUMENT_NAME);
        fs.writeFileSync(file, bytes, { mode: 0o600 });
        let opened: unknown;
        try {
          opened = await withTimeout(tools['open_document'].handler(store, { path: file }));
        } catch (err) {
          fs.rmSync(dir, { recursive: true, force: true });
          throw err;
        }
        if (isRecord(opened) && opened['ok'] === false) {
          fs.rmSync(dir, { recursive: true, force: true });
          const code = typeof opened['code'] === 'string' ? opened['code'] : 'E_FAILED';
          return send(res, STATUS_BY_CODE[code] ?? 422, opened);
        }
        const sessionId = isRecord(opened) ? String(opened['sessionId']) : '';
        sessions.set(sessionId, { dir, lastUse: Date.now(), tail: Promise.resolve() });
        return send(res, 200, opened);
      }

      if (method === 'POST' && parts[1] === 'tools' && parts.length === 3) {
        const name = parts[2];
        const tool = Object.prototype.hasOwnProperty.call(tools, name) ? tools[name] : undefined;
        if (!tool || NOT_OVER_HTTP.has(name)) throw new HttpError(404, 'E_NOT_FOUND', `No such tool "${name}".`, 'GET /v1/tools lists the tools.');
        const body = await readBody(req, maxJson);
        let params: unknown = {};
        if (body.length > 0) {
          try {
            params = JSON.parse(body.toString('utf8'));
          } catch {
            throw new HttpError(400, 'E_VALIDATION', 'The body is not valid JSON.');
          }
        }
        if (!isRecord(params)) throw new HttpError(400, 'E_VALIDATION', 'The body must be a JSON object.');
        if (name === 'new_document') return await newDocument(res, tool, params);
        const info = params['sessionId'] === undefined ? undefined : sessionOf(params['sessionId']);
        return await callTool(res, name, tool, prepare(name, params, info), info);
      }

      if (parts[1] === 'documents' && parts.length >= 3) {
        const id = parts[2];
        if (method === 'DELETE' && parts.length === 3) {
          sessionOf(id);
          await forget(id);
          return send(res, 200, { ok: true, closed: true });
        }
        if (method === 'GET' && parts.length === 4 && parts[3] === 'file') {
          const info = sessionOf(id);
          const saved = await withTimeout(inSession(info, () => tools['save_document'].handler(store, { sessionId: id })));
          if (isRecord(saved) && saved['ok'] === false) {
            const code = typeof saved['code'] === 'string' ? saved['code'] : 'E_FAILED';
            return send(res, STATUS_BY_CODE[code] ?? 422, saved);
          }
          const bytes = fs.readFileSync(path.join(info.dir, DOCUMENT_NAME));
          res.writeHead(200, { 'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', 'Content-Length': bytes.length, 'Content-Disposition': 'attachment; filename="document.docx"' });
          res.end(bytes);
          return;
        }
        if (parts[3] === 'files' && parts.length === 5) {
          const info = sessionOf(id);
          const name = checkName(parts[4], 'The file name');
          const target = path.join(info.dir, name);
          if (method === 'PUT') {
            const bytes = await readBody(req, maxUpload);
            if (dirSize(info.dir) + bytes.length > maxSessionBytes) throw new HttpError(413, 'E_LIMIT', `The session folder would pass ${maxSessionBytes} bytes.`, 'Upload a smaller file.');
            fs.writeFileSync(target, bytes, { mode: 0o600 });
            return send(res, 200, { ok: true, name, bytes: bytes.length });
          }
          if (method === 'GET') {
            if (!fs.existsSync(target) || !fs.statSync(target).isFile()) throw new HttpError(404, 'E_NOT_FOUND', `No file "${name}" in this session.`);
            const bytes = fs.readFileSync(target);
            res.writeHead(200, { 'Content-Type': 'application/octet-stream', 'Content-Length': bytes.length, 'Content-Disposition': `attachment; filename="${name}"` });
            res.end(bytes);
            return;
          }
        }
      }
      throw new HttpError(404, 'E_NOT_FOUND', 'No such route.');
    } finally {
      active -= 1;
    }
  };

  const server = http.createServer((req, res) => {
    res.setHeader('Cache-Control', 'no-store');
    res.setHeader('X-Content-Type-Options', 'nosniff');
    if (options.corsOrigin) {
      res.setHeader('Access-Control-Allow-Origin', options.corsOrigin);
      res.setHeader('Vary', 'Origin');
      res.setHeader('Access-Control-Allow-Headers', 'Authorization, Content-Type');
      res.setHeader('Access-Control-Allow-Methods', 'GET, POST, PUT, DELETE');
      if (req.method === 'OPTIONS') {
        res.writeHead(204);
        res.end();
        return;
      }
    }
    handle(req, res).catch((err) => {
      if (!res.headersSent) sendError(res, err);
      else res.destroy();
    });
  });
  server.requestTimeout = timeoutMs + 30_000;
  server.headersTimeout = 15_000;
  server.keepAliveTimeout = 5_000;
  server.maxHeadersCount = 50;
  server.on('clientError', (_err, socket) => socket.destroy());

  await new Promise<void>((resolve, reject) => {
    server.once('error', reject);
    server.listen(options.port ?? 8787, host, () => resolve());
  });
  const address = server.address() as AddressInfo;

  return {
    host,
    port: address.port,
    close: async () => {
      clearInterval(reaper);
      await new Promise<void>((resolve) => {
        server.close(() => resolve());
        server.closeAllConnections();
      });
      for (const id of [...sessions.keys()]) await forget(id);
      try {
        store.clear();
      } catch {
        /* dropped with the process */
      }
      if (madeWorkDir) fs.rmSync(workRoot, { recursive: true, force: true });
    },
  };
}
