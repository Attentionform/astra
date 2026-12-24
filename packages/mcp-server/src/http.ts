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
import * as zlib from 'zlib';
import AdmZip from '@attentionform/astra-engine/internal/adm-zip-safe';
import { TEMPLATE_NAMES, abbreviateHome, redactHostPaths, withExtraRoots } from '@attentionform/astra-engine/internal';
import { createMcpSessionStore, type McpSessionStore } from '@attentionform/astra-engine/internal/tool-layer/lib/session-store';
import { toolTable, describeValidationFailure, type Tool } from '@attentionform/astra-engine/internal/tool-layer/tool-table';

export interface HttpServerOptions {
  /** The bearer token that every request (but `/healthz`) must carry. At least 24 characters. */
  token: string;
  /** A second token that is taken as well, so that the token can be changed with no request refused. */
  secondToken?: string;
  /** The address to listen on. The default is `127.0.0.1`: other hosts need a choice, and a TLS proxy in front. */
  host?: string;
  /** The port. `0` picks a free one. The default is 8787. */
  port?: number;
  /** The folder that holds the session folders. A new private folder in the system temporary folder when omitted. */
  workDir?: string;
  /** The largest uploaded document or file, in bytes. The default is 25 MiB. */
  maxUploadBytes?: number;
  /** The most XML one document may unpack to, in bytes. Reading XML takes many times its size in memory. The default is 32 MiB. */
  maxXmlBytes?: number;
  /** The most XML that all open documents may unpack to together. The default is four times `maxXmlBytes`. */
  maxTotalXmlBytes?: number;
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
  /** What the XML of the uploaded document unpacked to. */
  xmlBytes: number;
}

/** The first bytes of a picture, recording, font or PDF file, which no parser reads as XML. */
// eslint-disable-next-line no-control-regex -- file signatures are bytes
const MEDIA_BYTES = /^(?:\x89PNG|\xff\xd8\xff|GIF8|BM|II\*\x00|MM\x00\*|\x01\x00\x00\x00|\xd7\xcd\xc6\x9a|RIFF|OggS|ID3|\x00\x00\x00.ftyp|%PDF-|\x00\x01\x00\x00|OTTO|wOFF|wOF2)/s;

/**
 * How many bytes of a package a parser may read, unpacked, or `limit + 1` once they pass the limit. A part can hold XML under any name, so
 * every part counts that is not a picture, recording, font or PDF file, and those of packages inside it. They are unpacked here with a ceiling, because the
 * sizes that a package states about itself are its sender's word.
 */
function unpackedXmlBytes(docx: Buffer, limit: number, depth = 0): number {
  let total = 0;
  try {
    for (const entry of new AdmZip(docx).getEntries()) {
      if (entry.isDirectory) continue;
      const packed = entry.getCompressedData();
      // The first bytes say what a part is, so a large picture is not unpacked to be passed over.
      const head = entry.header.method === 0 ? packed : zlib.inflateRawSync(packed.subarray(0, 128), { finishFlush: zlib.constants.Z_SYNC_FLUSH });
      if (MEDIA_BYTES.test(head.subarray(0, 12).toString('latin1')) && !/\.(?:xml|rels|vml)$/i.test(entry.entryName)) continue;
      const data = entry.header.method === 0 ? packed : zlib.inflateRawSync(packed, { maxOutputLength: Math.max(1, limit - total + 1) });
      if (data.subarray(0, 2).toString('latin1') !== 'PK') total += data.length;
      // No document nests packages this deep.
      else if (depth >= 8) return limit + 1;
      else total += unpackedXmlBytes(data, limit - total, depth + 1);
      if (total > limit) return limit + 1;
    }
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code === 'ERR_BUFFER_TOO_LARGE') return limit + 1;
    // A package that cannot be read is refused by the parser, with its own words.
  }
  return total;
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
  E_NEEDS_CHOICE: 409,
  E_LIMIT: 413,
  E_QUOTA: 429,
  // The renderer this server runs (LibreOffice, Word) failed or did not finish.
  E_RENDER: 502,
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
/** Cap on tracked client addresses for auth throttling, so a flood of addresses cannot grow memory without bound. */
const AUTH_MAX_ENTRIES = 10_000;
/** How long close() waits for timed-out work to finish before removing the work folder. */
const CLOSE_DRAIN_MS = 5_000;

function requirePositive(name: string, value: number | undefined, fallback: number): number {
  const n = value ?? fallback;
  if (typeof n !== 'number' || !Number.isFinite(n) || n <= 0) {
    throw new Error(`${name} must be a positive number.`);
  }
  return n;
}

function validateCorsOrigin(origin: string | undefined): string | undefined {
  if (origin === undefined) return undefined;
  let parsed: URL;
  try {
    parsed = new URL(origin);
  } catch {
    throw new Error(`Invalid corsOrigin "${origin}": use one exact http:// or https:// origin (for example https://app.example).`);
  }
  if ((parsed.protocol !== 'http:' && parsed.protocol !== 'https:') || parsed.origin !== origin || parsed.username || parsed.password) {
    throw new Error(`Invalid corsOrigin "${origin}": use one exact http:// or https:// origin without a wildcard, path, or query.`);
  }
  return parsed.origin;
}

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

const windowsPaths = process.platform === 'win32';
/** A folder as a pattern; on Windows either separator counts, as every spelling of a name does. */
const folderPattern = (folder: string): string => {
  const literal = folder.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return windowsPaths ? literal.replace(/\\\\|\//g, '[\\\\/]') : literal;
};
const either = (folders: readonly string[]): string => `(?:${[...new Set(folders)].sort((a, b) => b.length - a.length).map(folderPattern).join('|')})`;

/**
 * Takes the folders of the server out of a text. A session's folder goes with its random name, a file in it keeps its name, and a
 * session's folder named on its own is ".". A tool may write a folder in the home folder from `~`. A folder counts only as a whole
 * name, so that `~/work` is not found in `~/working`.
 */
export function folderScrubber(realRoot: string, workRoot: string): (text: string) => string {
  const folders = either([realRoot, workRoot, abbreviateHome(realRoot), abbreviateHome(workRoot)]);
  const separator = windowsPaths ? '[\\\\/]' : '/';
  const flags = windowsPaths ? 'gi' : 'g';
  const session = new RegExp(`${folders}${separator}s-[A-Za-z0-9]+(${separator}|(?![\\w-]))`, flags);
  const prefix = new RegExp(`${folders}${separator}`, flags);
  const bare = new RegExp(`${folders}(?![\\w-])`, flags);
  return (text) => text.replace(session, (_all, after: string) => (after ? '' : '.')).replace(prefix, '').replace(bare, '[redacted-path]');
}

export async function startHttpServer(options: HttpServerOptions): Promise<RunningHttpServer> {
  // The line end that a file or a variable leaves on a token is not part of it: a header cannot carry it.
  const tokens = [options.token, ...(options.secondToken === undefined ? [] : [options.secondToken])].map((token) => (typeof token === 'string' ? token.trim() : ''));
  if (tokens.some((token) => token.length < 24 || new Set(token).size < 4)) {
    throw new Error('The server needs a token of at least 24 characters (not blank or one repeated character). Make one with: (umask 077 && openssl rand -hex 32 > token)');
  }
  const corsOrigin = validateCorsOrigin(options.corsOrigin);
  if (!options.allowNetworkReferences) delete process.env.ASTRA_ALLOW_NETWORK_REFERENCES;
  const host = options.host ?? '127.0.0.1';
  const maxUpload = requirePositive('maxUploadBytes', options.maxUploadBytes, 25 * 1024 * 1024);
  const maxXml = requirePositive('maxXmlBytes', options.maxXmlBytes, 32 * 1024 * 1024);
  const maxTotalXml = requirePositive('maxTotalXmlBytes', options.maxTotalXmlBytes, 4 * maxXml);
  const maxJson = requirePositive('maxJsonBytes', options.maxJsonBytes, 8 * 1024 * 1024);
  const timeoutMs = requirePositive('requestTimeoutMs', options.requestTimeoutMs, 120_000);
  const maxConcurrent = requirePositive('maxConcurrent', options.maxConcurrent, 8);
  const maxSessions = requirePositive('maxSessions', options.maxSessions, 32);
  const idleMs = requirePositive('sessionIdleMs', options.sessionIdleMs, 15 * 60 * 1000);
  const maxSessionBytes = requirePositive('maxSessionBytes', options.maxSessionBytes, 200 * 1024 * 1024);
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

  // One document for each session, so the store holds as many as the sessions (its default is 10, which would close the documents of
  // idle sessions once more than 10 are open), and room for each to reach the upload limit.
  const store = options.store ?? createMcpSessionStore({ maxDocs: maxSessions, maxBytes: Math.max(200 * 1024 * 1024, maxSessions * maxUpload), idleMs: Math.max(idleMs, 30 * 60 * 1000), limitHint: 'start the server with a higher --max-sessions' });
  const tools = toolTable();
  const sessions = new Map<string, SessionInfo>();
  const failures = new Map<string, { count: number; since: number }>();
  const inflight = new Set<Promise<unknown>>();
  let active = 0;
  let pendingSessions = 0;
  let openingXmlBytes = 0;

  const sessionOf = (id: unknown): SessionInfo => {
    const info = typeof id === 'string' ? sessions.get(id) : undefined;
    if (!info) throw new HttpError(404, 'E_SESSION', `Unknown session "${String(id)}" (expired or never opened).`, 'Upload the document again with POST /v1/documents.');
    info.lastUse = Date.now();
    return info;
  };

  /** Runs `work` after the earlier work of the same session, scoped to that session's folder only. */
  const inSession = <T>(info: SessionInfo, work: () => Promise<T>): Promise<T> => {
    const scoped = (): Promise<T> => withExtraRoots([info.dir], path.delimiter, work);
    const mine = info.tail.then(scoped, scoped);
    info.tail = mine.catch(() => undefined);
    return mine;
  };

  /**
   * Runs `work` under the request timeout. If it times out, the caller's concurrency slot (and any pending session slot)
   * stays held until `work` finishes, and `onTimedOutSettled` cleans up anything `work` created afterward.
   */
  const runTimed = async <T>(
    work: Promise<T>,
    holdSlot: () => () => void,
    onTimedOutSettled?: (outcome: { ok: true; value: T } | { ok: false; err: unknown }) => Promise<void> | void,
  ): Promise<T> => {
    let timedOut = false;
    const tracked = work.then(
      (value) => ({ ok: true as const, value }),
      (err: unknown) => ({ ok: false as const, err }),
    );
    let timer: NodeJS.Timeout | undefined;
    const timeout = new Promise<never>((_, reject) => {
      timer = setTimeout(() => {
        timedOut = true;
        reject(new HttpError(504, 'E_TIMEOUT', `The request did not finish within ${timeoutMs} ms.`, 'The work may still complete: read the document again before you repeat an edit.', { maybeApplied: true }));
      }, timeoutMs);
    });
    try {
      const outcome = await Promise.race([tracked, timeout]);
      if (outcome.ok) return outcome.value;
      throw outcome.err;
    } catch (err) {
      if (timedOut) {
        const release = holdSlot();
        const bg = tracked
          .then((outcome) => onTimedOutSettled?.(outcome))
          .catch(() => undefined)
          .finally(() => {
            inflight.delete(bg);
            release();
          });
        inflight.add(bg);
      }
      throw err;
    } finally {
      if (timer) clearTimeout(timer);
    }
  };

  const cleanupLateSession = async (outcome: { ok: true; value: unknown } | { ok: false; err: unknown }, dir: string): Promise<void> => {
    const made = outcome.ok && isRecord(outcome.value) && outcome.value['ok'] !== false ? outcome.value['sessionId'] : undefined;
    if (typeof made === 'string') {
      try {
        await withExtraRoots([dir], path.delimiter, () => tools['close_document'].handler(store, { sessionId: made }));
      } catch {
        /* closed below with the folder */
      }
    }
    fs.rmSync(dir, { recursive: true, force: true });
  };

  const recordAuthFailure = (addr: string, existing: { count: number; since: number } | undefined): void => {
    const now = Date.now();
    if (existing && now - existing.since < AUTH_WINDOW_MS) {
      existing.count += 1;
      failures.set(addr, existing);
      return;
    }
    if (failures.size >= AUTH_MAX_ENTRIES) {
      for (const [k, v] of failures) if (now - v.since >= AUTH_WINDOW_MS) failures.delete(k);
      if (failures.size >= AUTH_MAX_ENTRIES) {
        const oldest = failures.keys().next().value;
        if (oldest !== undefined) failures.delete(oldest);
      }
    }
    failures.set(addr, { count: 1, since: now });
  };

  const forget = async (id: string): Promise<void> => {
    const info = sessions.get(id);
    if (!info) return;
    sessions.delete(id);
    await info.tail.catch(() => undefined);
    try {
      await withExtraRoots([info.dir], path.delimiter, () => tools['close_document'].handler(store, { sessionId: id }));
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
    if (name === 'new_document' && out['template'] !== undefined) {
      if (typeof out['template'] !== 'string') {
        throw new HttpError(400, 'E_VALIDATION', 'template must be the name of a built-in template.');
      }
      const tpl = out['template'].trim();
      if (!(TEMPLATE_NAMES as readonly string[]).includes(tpl)) {
        throw new HttpError(403, 'E_SANDBOX', `Only built-in template names are accepted over HTTP (${TEMPLATE_NAMES.join(', ')}).`, 'Use a built-in template name such as "report", or upload a document with POST /v1/documents.');
      }
      out['template'] = tpl;
    }
    if (!options.allowNetworkReferences) {
      if (out['allowNetworkReferences'] === true) {
        throw new HttpError(403, 'E_SANDBOX', 'This server does not allow loading content from the network while it renders.', 'Leave allowNetworkReferences out.');
      }
      if (name === 'export_document' && out['format'] === 'pdf') out['allowNetworkReferences'] = false;
      if (name === 'visual_inspect' && out['withVisual'] === true) out['allowNetworkReferences'] = false;
    }
    const guide = out['styleGuide'];
    if (guide !== undefined && !(typeof guide === 'string' && /^[A-Za-z][A-Za-z0-9_-]{0,63}$/.test(guide))) {
      throw new HttpError(400, 'E_VALIDATION', 'styleGuide must be the name of a built-in guide over HTTP.', 'Use a name such as "legal".');
    }
    // Before the file names are read: a folder for page images is not taken at all, whatever it says.
    if (name === 'visual_inspect') {
      if (params['outputDir'] !== undefined) {
        throw new HttpError(400, 'E_VALIDATION', 'outputDir is not taken over HTTP: the page images are written to the session.', 'Leave outputDir out; download each image named in the result with GET /v1/documents/<sessionId>/files/<name>.');
      }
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
      out['outputDir'] = info.dir;
    }
    return out;
  };

  /** The text of a result with the server's folders taken out: a client sees file names, never paths. */
  const withoutFolders = folderScrubber(realRoot, workRoot);
  const scrubString = (text: string, redactAll: boolean): string => {
    const out = withoutFolders(text);
    return redactAll ? redactHostPaths(out) : out;
  };
  const publish = (value: unknown, isError = false): string =>
    JSON.stringify(value, (_k, v: unknown) => (typeof v === 'string' ? scrubString(v, isError) : v));

  const send = (res: http.ServerResponse, status: number, body: unknown, extraHeaders: Record<string, string> = {}): void => {
    const text = publish(body, status >= 400);
    res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8', 'Content-Length': Buffer.byteLength(text), ...extraHeaders });
    res.end(text);
  };

  const sendError = (res: http.ServerResponse, err: unknown): void => {
    if (err instanceof HttpError) {
      send(res, err.status, { ok: false, code: err.code, message: err.message, ...(err.remedy ? { remedy: err.remedy } : {}), ...(err.extra ?? {}) }, { ...(err.status === 503 ? { 'Retry-After': '1' } : {}), ...(err.headers ?? {}) });
      return;
    }
    send(res, 500, { ok: false, code: 'E_INTERNAL', message: 'The request failed.' });
  };

  /** Calls a tool and sends its result, with the status of its error code when it failed. */
  const callTool = async (res: http.ServerResponse, name: string, tool: Tool, params: Record<string, unknown>, info: SessionInfo | undefined, id: string | undefined, holdSlot: () => () => void): Promise<void> => {
    const parsed = tool.schema.safeParse(params);
    if (!parsed.success) {
      const why = describeValidationFailure(name, parsed.error.issues, params);
      throw new HttpError(400, 'E_VALIDATION', why.message, `${why.remedy} GET /v1/tools lists the tools.`);
    }
    const run = async (): Promise<unknown> => {
      if (info && id !== undefined && sessions.get(id) !== info) {
        throw new HttpError(404, 'E_SESSION', `Unknown session "${id}" (expired or never opened).`, 'Upload the document again with POST /v1/documents.');
      }
      return tool.handler(store, parsed.data);
    };
    const result = await runTimed(info ? inSession(info, run) : run(), holdSlot);
    if (info) {
      info.lastUse = Date.now();
      if (dirSize(info.dir) > maxSessionBytes) {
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
    if (info && name === 'close_document' && typeof id === 'string') {
      await forget(id);
    }
    send(res, 200, result);
  };

  /**
   * new_document over HTTP: the server makes the session and its folder and names the file, as an upload does;
   * the result's sessionId works with every tool and with GET /v1/documents/<sessionId>/file.
   */
  const newDocument = async (res: http.ServerResponse, tool: Tool, params: Record<string, unknown>, holdSlot: () => () => void): Promise<void> => {
    for (const key of ['sessionId', 'outPath'] as const) {
      if (params[key] !== undefined) {
        throw new HttpError(400, 'E_VALIDATION', `${key} is not taken by new_document over HTTP: the server keeps the new document in a session of its own.`, 'Leave it out; the result gives the sessionId, and GET /v1/documents/<sessionId>/file downloads the document.');
      }
    }
    const prepared = prepare('new_document', params, undefined);
    if (sessions.size + pendingSessions >= maxSessions) throw new HttpError(429, 'E_QUOTA', `The server holds ${sessions.size + pendingSessions} open sessions, its limit.`, 'Close a session (DELETE /v1/documents/<sessionId>) or wait.');
    pendingSessions += 1;
    let sessionHeld = false;
    let deferred = false;
    const holdBoth = () => {
      sessionHeld = true;
      deferred = true;
      const releaseActive = holdSlot();
      return () => {
        pendingSessions -= 1;
        releaseActive();
      };
    };
    const dir = fs.mkdtempSync(path.join(realRoot, 's-'));
    fs.chmodSync(dir, 0o700);
    try {
      const parsed = tool.schema.safeParse({ ...prepared, outPath: path.join(dir, DOCUMENT_NAME) });
      if (!parsed.success) {
        const why = describeValidationFailure('new_document', parsed.error.issues, params);
        throw new HttpError(400, 'E_VALIDATION', why.message, `${why.remedy} GET /v1/tools lists the tools.`);
      }
      const task = withExtraRoots([dir], path.delimiter, () => tool.handler(store, parsed.data));
      const made = await runTimed(task, holdBoth, (outcome) => cleanupLateSession(outcome, dir));
      if (isRecord(made) && made['ok'] === false) {
        fs.rmSync(dir, { recursive: true, force: true });
        const code = typeof made['code'] === 'string' ? made['code'] : 'E_FAILED';
        return send(res, STATUS_BY_CODE[code] ?? 422, made);
      }
      const sessionId = isRecord(made) ? String(made['sessionId']) : '';
      sessions.set(sessionId, { dir, lastUse: Date.now(), tail: Promise.resolve(), xmlBytes: 0 });
      return send(res, 200, made);
    } catch (err) {
      if (!deferred) fs.rmSync(dir, { recursive: true, force: true });
      throw err;
    } finally {
      if (!sessionHeld) pendingSessions -= 1;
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
    // The right token is always served: callers behind one proxy share an address, and one of them must not lock out the others. The limit on an
    // address only quiets a caller that keeps sending wrong ones; the defence against guessing is the strength the token must have.
    if (!given || !tokens.some((token) => sameToken(given, token))) {
      const address = req.socket.remoteAddress ?? 'unknown';
      const failed = failures.get(address);
      if (failed && Date.now() - failed.since < AUTH_WINDOW_MS && failed.count >= 10) {
        const wait = Math.max(1, Math.ceil((failed.since + AUTH_WINDOW_MS - Date.now()) / 1000));
        throw new HttpError(429, 'E_QUOTA', 'Too many requests with a wrong token.', `Wait ${wait} seconds.`, undefined, { 'Retry-After': String(wait) });
      }
      recordAuthFailure(address, failed);
      res.setHeader('WWW-Authenticate', 'Bearer');
      throw new HttpError(401, 'E_AUTH', 'A valid bearer token is required.', 'Send the header "Authorization: Bearer <token>".');
    }

    if (active >= maxConcurrent) throw new HttpError(503, 'E_BUSY', 'The server is busy.', 'Try again in a moment.');
    active += 1;
    let slotHeld = false;
    const holdSlot = () => {
      slotHeld = true;
      return () => { active -= 1; };
    };
    try {
      return await withExtraRoots([realRoot], path.delimiter, async () => {
        if (parts[0] !== 'v1') throw new HttpError(404, 'E_NOT_FOUND', 'No such route.');

        if (method === 'GET' && parts[1] === 'tools' && parts.length === 2) {
          return send(res, 200, { ok: true, tools: Object.keys(tools).filter((n) => !NOT_OVER_HTTP.has(n)) });
        }

        if (method === 'POST' && parts[1] === 'documents' && parts.length === 2) {
          if (sessions.size + pendingSessions >= maxSessions) throw new HttpError(429, 'E_QUOTA', `The server holds ${sessions.size + pendingSessions} open sessions, its limit.`, 'Close a session (DELETE /v1/documents/<sessionId>) or wait.');
          pendingSessions += 1;
          let sessionHeld = false;
          let deferred = false;
          const holdBoth = () => {
            sessionHeld = true;
            deferred = true;
            const releaseActive = holdSlot();
            return () => {
              pendingSessions -= 1;
              releaseActive();
            };
          };
          let dir: string | undefined;
          let held = 0;
          try {
            const bytes = await readBody(req, maxUpload);
            if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) throw new HttpError(400, 'E_VALIDATION', 'The body is not a .docx file (a ZIP archive).', 'Send the bytes of the document.');
            const xmlBytes = unpackedXmlBytes(bytes, maxXml);
            if (xmlBytes > maxXml) throw new HttpError(413, 'E_LIMIT', `The XML of the document unpacks to more than ${maxXml} bytes, the limit of this server.`, 'Send a smaller document, or start the server with a higher --max-xml-mb and more memory.');
            const open = [...sessions.values()].reduce((sum, info) => sum + info.xmlBytes, 0) + openingXmlBytes;
            if (open + xmlBytes > maxTotalXml) throw new HttpError(429, 'E_QUOTA', 'The open documents leave no room for this one in the memory of the server.', 'Close a session (DELETE /v1/documents/<sessionId>) or wait.');
            // Held until the document is a session or is given up, so that uploads that arrive together are counted together.
            openingXmlBytes += xmlBytes;
            held = xmlBytes;
            dir = fs.mkdtempSync(path.join(realRoot, 's-'));
            fs.chmodSync(dir, 0o700);
            const file = path.join(dir, DOCUMENT_NAME);
            fs.writeFileSync(file, bytes, { mode: 0o600 });
            const sessionDir = dir;
            const task = withExtraRoots([sessionDir], path.delimiter, () => tools['open_document'].handler(store, { path: file }));
            const opened = await runTimed(task, holdBoth, (outcome) => cleanupLateSession(outcome, sessionDir));
            if (isRecord(opened) && opened['ok'] === false) {
              fs.rmSync(sessionDir, { recursive: true, force: true });
              const code = typeof opened['code'] === 'string' ? opened['code'] : 'E_FAILED';
              return send(res, STATUS_BY_CODE[code] ?? 422, opened);
            }
            const sessionId = isRecord(opened) ? String(opened['sessionId']) : '';
            sessions.set(sessionId, { dir: sessionDir, lastUse: Date.now(), tail: Promise.resolve(), xmlBytes });
            return send(res, 200, opened);
          } catch (err) {
            if (dir && !deferred) fs.rmSync(dir, { recursive: true, force: true });
            throw err;
          } finally {
            openingXmlBytes -= held;
            if (!sessionHeld) pendingSessions -= 1;
          }
        }

        if (method === 'POST' && parts[1] === 'tools' && parts.length === 3) {
          const name = parts[2];
          const tool = Object.prototype.hasOwnProperty.call(tools, name) ? tools[name] : undefined;
          if (NOT_OVER_HTTP.has(name)) throw new HttpError(404, 'E_NOT_FOUND', `"${name}" is not served over HTTP: a client has no file of the server to name.`, 'Upload the document with POST /v1/documents.');
          if (!tool) throw new HttpError(404, 'E_NOT_FOUND', `No such tool "${name}".`, 'GET /v1/tools lists the tools.');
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
          if (name === 'new_document') return await newDocument(res, tool, params, holdSlot);
          const id = typeof params['sessionId'] === 'string' ? params['sessionId'] : undefined;
          const info = params['sessionId'] === undefined ? undefined : sessionOf(params['sessionId']);
          return await callTool(res, name, tool, prepare(name, params, info), info, id, holdSlot);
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
            const result = await runTimed(inSession(info, async (): Promise<{ failed: Record<string, unknown> } | { bytes: Buffer }> => {
              if (sessions.get(id) !== info) throw new HttpError(404, 'E_SESSION', `Unknown session "${id}" (expired or never opened).`, 'Upload the document again with POST /v1/documents.');
              const saved = await tools['save_document'].handler(store, { sessionId: id });
              if (isRecord(saved) && saved['ok'] === false) return { failed: saved };
              return { bytes: fs.readFileSync(path.join(info.dir, DOCUMENT_NAME)) };
            }), holdSlot);
            if ('failed' in result) {
              const code = typeof result.failed['code'] === 'string' ? result.failed['code'] : 'E_FAILED';
              return send(res, STATUS_BY_CODE[code] ?? 422, result.failed);
            }
            res.writeHead(200, { 'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', 'Content-Length': result.bytes.length, 'Content-Disposition': 'attachment; filename="document.docx"' });
            res.end(result.bytes);
            return;
          }
          if (parts[3] === 'files' && parts.length === 5) {
            const info = sessionOf(id);
            const name = checkName(parts[4], 'The file name');
            const target = path.join(info.dir, name);
            if (method === 'PUT') {
              const bytes = await readBody(req, maxUpload);
              await runTimed(inSession(info, async () => {
                if (sessions.get(id) !== info) throw new HttpError(404, 'E_SESSION', `Unknown session "${id}" (expired or never opened).`, 'Upload the document again with POST /v1/documents.');
                const existing = fs.existsSync(target) && fs.statSync(target).isFile() ? fs.statSync(target).size : 0;
                if (dirSize(info.dir) - existing + bytes.length > maxSessionBytes) throw new HttpError(413, 'E_LIMIT', `The session folder would pass ${maxSessionBytes} bytes.`, 'Upload a smaller file.');
                fs.writeFileSync(target, bytes, { mode: 0o600 });
              }), holdSlot);
              return send(res, 200, { ok: true, name, bytes: bytes.length });
            }
            if (method === 'GET') {
              const bytes = await runTimed(inSession(info, async () => {
                if (sessions.get(id) !== info) throw new HttpError(404, 'E_SESSION', `Unknown session "${id}" (expired or never opened).`, 'Upload the document again with POST /v1/documents.');
                if (!fs.existsSync(target) || !fs.statSync(target).isFile()) throw new HttpError(404, 'E_NOT_FOUND', `No file "${name}" in this session.`);
                return fs.readFileSync(target);
              }), holdSlot);
              res.writeHead(200, { 'Content-Type': 'application/octet-stream', 'Content-Length': bytes.length, 'Content-Disposition': `attachment; filename="${name}"` });
              res.end(bytes);
              return;
            }
          }
        }
        throw new HttpError(404, 'E_NOT_FOUND', 'No such route.');
      });
    } finally {
      if (!slotHeld) active -= 1;
    }
  };

  const server = http.createServer((req, res) => {
    res.setHeader('Cache-Control', 'no-store');
    res.setHeader('X-Content-Type-Options', 'nosniff');
    if (corsOrigin) {
      res.setHeader('Vary', 'Origin');
      const origin = req.headers.origin;
      if (origin === undefined || origin === corsOrigin) {
        res.setHeader('Access-Control-Allow-Origin', corsOrigin);
        res.setHeader('Access-Control-Allow-Headers', 'Authorization, Content-Type');
        res.setHeader('Access-Control-Allow-Methods', 'GET, POST, PUT, DELETE');
      }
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
      if (inflight.size > 0) {
        await Promise.race([
          Promise.allSettled([...inflight]),
          new Promise<void>((resolve) => setTimeout(resolve, CLOSE_DRAIN_MS).unref()),
        ]);
      }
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
