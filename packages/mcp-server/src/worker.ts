/**
 * The worker: the same tools as the MCP server, over standard input and output as JSON lines.
 *
 * A program that is not an MCP client (a Python or .NET host, a test harness) starts `astra --stdio-worker` once and sends one JSON object per line.
 * Parsed documents stay in memory between requests, so a request costs no start-up. The protocol is written in `docs/worker-protocol.md`; this file
 * is the whole implementation of it. Standard output carries protocol lines only; logs go to standard error.
 */
import { networkRefusal } from '@attentionform/astra-engine/internal/tool-layer/lib/mcp/errors';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import type { Readable, Writable } from 'stream';
import { z } from 'zod';
import { latexToOmml } from '@attentionform/astra-engine/internal';
import { canonicalizeForAsset, writeFileNoFollow, writeFileNoFollowSync, isPathInsideDir, extraRootsSetting, withExtraRoots, withOnlyRoots, sanitizeDocxBuffer, SanitizeChoicesSchema, type SanitizeChoices } from '@attentionform/astra-engine/internal';
import { createMcpSessionStore, getMcpAllowedRoots, type McpSessionStore } from '@attentionform/astra-engine/internal/tool-layer/lib/session-store';
import { handleInspectDocument, handleOpenBytes } from '@attentionform/astra-engine/internal/tool-layer/lib/mcp/handlers/open-inspect';
import { showHostPathsInErrors, mcpErrorFrom } from '@attentionform/astra-engine/internal/tool-layer/lib/mcp/errors';
import { toolTable, describeValidationFailure, toolErrorBody, type Tool, type ToolErrorBody } from '@attentionform/astra-engine/internal/tool-layer/tool-table';
import packageJson from '../package.json';

/** The version of the line protocol. It rises only when a message changes in a way that an older client cannot read. */
export const WORKER_PROTOCOL_VERSION = 1;

export const WORKER_DEFAULT_LIMITS = {
  /** The longest line that the worker reads, in bytes. A longer line is refused and skipped. */
  maxLineBytes: 64 * 1024 * 1024,
  /** How long a request may run, in milliseconds, when it names no limit. */
  defaultTimeoutMs: 120_000,
  /** The largest result that is sent in the response line; a larger one is written to a file and the response names it. */
  maxInlineBytes: 4 * 1024 * 1024,
  /** Requests that run at once; the others wait. */
  maxInFlight: 16,
} as const;

/** The names of the tools that the worker serves, in the order of the table. */
export function workerToolNames(): string[] {
  return Object.keys(toolTable());
}

export interface WorkerOptions {
  input: Readable;
  output: Writable;
  store?: McpSessionStore;
  /** Folders allowed for this client only, in addition to the process's own (the session daemon gives each client its own). */
  extraRoots?: readonly string[];
  /** With `extraRoots`: the folders of each session, shared by the clients of one daemon. A session keeps the folders of the client that opened it, whoever uses it later. */
  sessionRoots?: Map<string, readonly string[]>;
  maxLineBytes?: number;
  defaultTimeoutMs?: number;
  maxInlineBytes?: number;
  maxInFlight?: number;
  /** The folder for results that are too large for a line. A private folder in the system temporary folder when omitted. */
  spillDir?: string;
  /**
   * Leave the open documents open when this worker ends. For a store that several workers share (the CLI session daemon runs one worker for each
   * connection), so that a client that disconnects does not close the documents that others, or its own next command, use.
   */
  keepSessions?: boolean;
  /** The most documents open at once (default 10), and their total size in bytes (default 200 MiB). Used when `store` is not given. */
  maxDocuments?: number;
  maxMemoryBytes?: number;
  /** Show host paths in error messages and remedies instead of redacting them: for a client that is the program on this machine, not a model. */
  showHostPaths?: boolean;
}

type ErrorBody = ToolErrorBody;
interface Running { cancel: (code: 'E_CANCELLED') => void }

const isRecord = (v: unknown): v is Record<string, unknown> => typeof v === 'object' && v !== null && !Array.isArray(v);

/**
 * Runs the worker until the input ends or a `shutdown` request arrives. Resolves with the exit code. Open documents are closed first.
 */
export async function runWorker(options: WorkerOptions): Promise<number> {
  if (options.showHostPaths) showHostPathsInErrors(true);
  const store =
    options.store ??
    createMcpSessionStore({
      ...(options.maxDocuments !== undefined ? { maxDocs: options.maxDocuments } : {}),
      ...(options.maxMemoryBytes !== undefined ? { maxBytes: options.maxMemoryBytes } : {}),
      limitHint: 'start the worker with a higher --max-documents or --max-memory-mb (Python: Astra(max_documents=..., max_memory_mb=...))',
    });
  const tools = toolTable();
  // Methods of the protocol that are not tools: they are not listed, and no agent sees them.
  const openBytes: Tool = {
    schema: z.strictObject({ path: z.string().min(1), author: z.string().max(100).optional(), stripMacros: z.boolean().optional() }),
    handler: async (s, input) => {
      const { path: file, author, stripMacros } = input as { path: string; author?: string; stripMacros?: boolean };
      // The bytes of the upload, staged by the client in one of its folders (the same check as for a result file).
      const staged = allowedResultPath(file);
      if (!staged) return { ok: false, code: 'E_SANDBOX', message: 'The staged file is not inside an allowed folder.', remedy: 'Write it inside a folder named with --allowed-dir.' };
      return handleOpenBytes(s, { bytes: await fs.promises.readFile(staged), ...(author !== undefined ? { author } : {}), ...(stripMacros !== undefined ? { stripMacros } : {}) });
    },
  };
  // A cleaned copy of a staged file, written beside it: no session is opened, so no document of the client is pushed out by it.
  const sanitizeCopy: Tool = {
    schema: z.strictObject({ path: z.string().min(1), outPath: z.string().min(1), ...SanitizeChoicesSchema.shape }),
    handler: async (_s, input) => {
      const { path: file, outPath, ...choices } = input as { path: string; outPath: string } & SanitizeChoices;
      const staged = allowedResultPath(file);
      const target = allowedResultPath(outPath);
      if (!staged || !target) return { ok: false, code: 'E_SANDBOX', message: 'The staged file is not inside an allowed folder.', remedy: 'Write it inside a folder named with --allowed-dir.' };
      try {
        const { buffer, report } = sanitizeDocxBuffer(await fs.promises.readFile(staged), choices);
        // Not through a link that leads out of the allowed folder.
        await writeFileNoFollow(target, buffer);
        return { ok: true, report };
      } catch (err) {
        return mcpErrorFrom(err, 'E_VALIDATION', 'Pass the bytes of a .docx file.');
      }
    },
  };
  const privateMethods: Record<string, Tool> = { open_bytes: openBytes, sanitize_copy: sanitizeCopy };
  const maxLineBytes = options.maxLineBytes ?? WORKER_DEFAULT_LIMITS.maxLineBytes;
  const defaultTimeoutMs = options.defaultTimeoutMs ?? WORKER_DEFAULT_LIMITS.defaultTimeoutMs;
  const maxInlineBytes = options.maxInlineBytes ?? WORKER_DEFAULT_LIMITS.maxInlineBytes;
  const maxInFlight = options.maxInFlight ?? WORKER_DEFAULT_LIMITS.maxInFlight;
  let spillDir = options.spillDir;
  let spillCount = 0;
  const running = new Map<string, Running>();
  /** The key of a request in `running`: a number and a string with the same digits are two different ids. */
  const keyOf = (id: unknown): string => `${typeof id === 'number' ? 'n' : 's'}:${String(id)}`;
  const tails = new Map<string, Promise<unknown>>();
  const pending: Array<() => void> = [];
  let inFlight = 0;
  let shuttingDown = false;
  let ended = false;
  const done = new Set<Promise<void>>();
  /** The work of requests, which can outlast their response (a request that timed out or was cancelled keeps running). */
  const working = new Set<Promise<unknown>>();

  const send = (line: Record<string, unknown>): void => {
    if (ended) return;
    options.output.write(`${JSON.stringify(line)}\n`);
  };
  const fail = (id: unknown, error: ErrorBody): void => send({ type: 'response', id: id ?? null, ok: false, error });

  send({
    type: 'ready',
    protocol: WORKER_PROTOCOL_VERSION,
    server: 'astra-worker',
    version: (packageJson as { version?: string }).version ?? '0.0.0',
    pid: process.pid,
    tools: Object.keys(tools),
    limits: { maxLineBytes, defaultTimeoutMs, maxInlineBytes, maxInFlight },
  });

  /**
   * The place a result file may be written: the path with every symbolic link resolved (the nearest folder that exists is resolved, and the
   * rest is added), inside an allowed folder that is resolved the same way. A link inside an allowed folder that leads out of it is refused.
   * Returns the resolved path, or null.
   */
  const allowedResultPath = (p: string): string | null => {
    if (!path.isAbsolute(p)) return null;
    const target = canonicalizeForAsset(path.resolve(p));
    for (const root of getMcpAllowedRoots()) {
      const base = canonicalizeForAsset(path.resolve(root));
      if (target !== base && isPathInsideDir(target, base)) return target;
    }
    return null;
  };

  /** The response for a result: inline, or a file when it is too large or the request named one. */
  const resultLine = (id: unknown, result: unknown, resultPath: unknown): Record<string, unknown> => {
    const text = JSON.stringify(result);
    const bytes = Buffer.byteLength(text);
    let target: string | null = null;
    if (typeof resultPath === 'string') {
      target = allowedResultPath(resultPath);
      if (!target) {
        return { type: 'response', id, ok: false, error: { code: 'E_SANDBOX', message: `resultPath '${resultPath}' is not inside an allowed folder.`, remedy: 'Give an absolute path inside a folder named with --allowed-dir, or leave resultPath out.' } };
      }
    } else if (bytes > maxInlineBytes) {
      spillDir ??= fs.mkdtempSync(path.join(os.tmpdir(), 'astra-worker-'));
      spillCount += 1;
      target = path.join(spillDir, `result-${spillCount}-${keyOf(id).replace(/[^A-Za-z0-9_-]/g, '_')}.json`);
    }
    if (!target) return { type: 'response', id, ok: true, result };
    fs.mkdirSync(path.dirname(target), { recursive: true });
    try {
      writeFileNoFollowSync(target, text);
    } catch (err) {
      return { type: 'response', id, ok: false, error: { code: 'E_SANDBOX', message: err instanceof Error ? err.message : String(err), remedy: 'Name a plain file, not a link.' } };
    }
    return { type: 'response', id, ok: true, resultPath: target, bytes };
  };

  const execute = (id: string | number, method: string, params: Record<string, unknown>, timeoutMs: number, resultPath: unknown, everyRow: boolean, onlyRoots?: readonly string[]): Promise<void> => {
    const listed = privateMethods[method] ?? tools[method];
    const tool = everyRow ? { ...listed!, handler: (s: McpSessionStore, input: unknown) => handleInspectDocument(s, input, true) } : listed;
    const sessionKey = typeof params['sessionId'] === 'string' ? params['sessionId'] : null;
    return new Promise<void>((finish) => {
      let settled = false;
      let started = false;
      const settle = (line: Record<string, unknown>): void => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        running.delete(keyOf(id));
        send(line);
        finish();
      };
      const stop = (code: 'E_CANCELLED' | 'E_TIMEOUT', message: string): void =>
        settle({ type: 'response', id, ok: false, error: { code, message, maybeApplied: started, remedy: started ? 'The work was already running and may still complete: read the document again before you retry.' : 'Nothing was done; send the request again.' } });
      running.set(keyOf(id), { cancel: () => stop('E_CANCELLED', 'The request was cancelled.') });
      const timer = setTimeout(() => stop('E_TIMEOUT', `The request did not finish within ${timeoutMs} ms.`), timeoutMs);

      const work = async (): Promise<void> => {
        await acquire();
        if (settled) { release(); return; }
        started = true;
        try {
          const asked = sessionKey ?? undefined;
          const scoped = options.extraRoots ? [...options.extraRoots, ...((asked !== undefined && options.sessionRoots?.get(asked)) || [])] : null;
          const run = () =>
            scoped
              ? withExtraRoots([...extraRootsSetting().split(path.delimiter).filter(Boolean), ...scoped], path.delimiter, () => tool.handler(store, params))
              : tool.handler(store, params);
          // `onlyRoots` narrows one request: an agent's call reaches these folders and no other. It never widens what the worker was started with.
          let raw: unknown;
          // A request scoped for an agent comes from an assistant; one without comes from the program that holds the document.
          const network = onlyRoots ? networkRefusal(params) : undefined;
          if (network) return settle({ type: 'response', id, ok: false, error: { code: network.code, message: network.message, remedy: network.remedy } });
          if (onlyRoots) {
            const served = scoped ? withExtraRoots(scoped, path.delimiter, getMcpAllowedRoots) : getMcpAllowedRoots();
            const narrowed = onlyRoots.filter((dir) => served.some((root) => isPathInsideDir(canonicalizeForAsset(path.resolve(dir)), canonicalizeForAsset(path.resolve(root)))));
            raw = await withOnlyRoots(narrowed, path.delimiter, () => tool.handler(store, params));
          } else raw = await run();
          if (options.extraRoots && options.sessionRoots && isRecord(raw)) {
            if (typeof raw['sessionId'] === 'string' && (method === 'open_document' || method === 'new_document' || method === 'open_bytes')) options.sessionRoots.set(raw['sessionId'], options.extraRoots);
            if (method === 'close_document' && asked !== undefined) options.sessionRoots.delete(asked);
          }
          if (isRecord(raw) && raw['ok'] === false) settle({ type: 'response', id, ok: false, error: toolErrorBody(raw) });
          else settle(resultLine(id, raw, resultPath));
        } catch (err) {
          settle({ type: 'response', id, ok: false, error: { code: 'E_INTERNAL', message: err instanceof Error ? err.message.split('\n')[0] : String(err) } });
        } finally {
          release();
        }
      };
      // Requests for one document run one after another, in the order they came; requests for different documents run together.
      const previous = sessionKey === null ? Promise.resolve() : tails.get(sessionKey) ?? Promise.resolve();
      const mine = previous.then(work, work);
      if (sessionKey !== null) tails.set(sessionKey, mine);
      working.add(mine);
      void mine.then(() => {
        working.delete(mine);
        if (sessionKey !== null && tails.get(sessionKey) === mine) tails.delete(sessionKey);
      });
    });
  };

  // At most `maxInFlight` requests run at once. A request waits for its turn with its time limit already running, and can be cancelled meanwhile.
  const acquire = async (): Promise<void> => {
    if (inFlight < maxInFlight) { inFlight += 1; return; }
    await new Promise<void>((resolve) => pending.push(resolve));
  };
  const release = (): void => {
    const next = pending.shift();
    if (next) next();
    else inFlight -= 1;
  };

  const handle = (line: string): void => {
    let message: unknown;
    try {
      message = JSON.parse(line);
    } catch {
      fail(null, { code: 'E_PROTOCOL', message: 'The line is not valid JSON.', remedy: 'Send one JSON object per line, ending with a newline.' });
      return;
    }
    if (!isRecord(message) || typeof message['method'] !== 'string' || !(typeof message['id'] === 'string' || typeof message['id'] === 'number')) {
      fail(isRecord(message) ? message['id'] : null, { code: 'E_PROTOCOL', message: "A request needs an 'id' (string or number) and a 'method' (string).", remedy: 'Send {"id":"1","method":"open_document","params":{...}}.' });
      return;
    }
    const id = message['id'] as string | number;
    const method = message['method'];
    const params = message['params'] === undefined ? {} : message['params'];
    if (!isRecord(params)) {
      fail(id, { code: 'E_PROTOCOL', message: "'params' must be an object." });
      return;
    }
    if (shuttingDown) {
      fail(id, { code: 'E_SHUTTING_DOWN', message: 'The worker is shutting down.' });
      return;
    }
    switch (method) {
      case 'hello': {
        const wanted = Array.isArray(params['protocol']) ? params['protocol'] : [params['protocol']];
        if (!wanted.includes(WORKER_PROTOCOL_VERSION)) {
          fail(id, { code: 'E_VERSION', message: `This worker speaks protocol ${WORKER_PROTOCOL_VERSION}; the client asked for ${JSON.stringify(wanted)}.`, remedy: 'Use a client and a worker of the same major version.' });
          return;
        }
        send({ type: 'response', id, ok: true, result: { protocol: WORKER_PROTOCOL_VERSION } });
        return;
      }
      case 'ping':
        send({ type: 'response', id, ok: true, result: { pong: true } });
        return;
      case 'tools':
        send({ type: 'response', id, ok: true, result: { tools: Object.keys(tools) } });
        return;
      case 'cancel': {
        const job = running.get(keyOf(params['id']));
        if (job) job.cancel('E_CANCELLED');
        send({ type: 'response', id, ok: true, result: { cancelled: job !== undefined } });
        return;
      }
      case 'shutdown':
        shuttingDown = true;
        send({ type: 'response', id, ok: true, result: { closing: true } });
        options.input.unpipe?.();
        options.input.pause?.();
        finishInput();
        return;
      // For the Python SDK's `latex_to_omml`. Not a tool: no agent sees it.
      case 'latex_to_omml': {
        try {
          const latex = params['latex'];
          send({ type: 'response', id, ok: true, result: { omml: latexToOmml(typeof latex === 'string' ? latex : '', { display: params['display'] === true }) } });
        } catch (err) {
          const why = err instanceof Error ? err.message : String(err);
          fail(id, { code: 'E_VALIDATION', message: why.replace(/^E_VALIDATION:\s*/, ''), remedy: 'Simplify the formula; the message names the part with no Word form.' });
        }
        return;
      }
      default:
    }
    const tool = privateMethods[method] ?? tools[method];
    if (!tool) {
      fail(id, { code: 'E_METHOD', message: `Unknown method '${method}'.`, remedy: `Use one of: hello, ping, tools, cancel, shutdown, ${Object.keys(tools).join(', ')}.` });
      return;
    }
    if (running.has(keyOf(id))) {
      fail(id, { code: 'E_PROTOCOL', message: `The id '${id}' is already in use by a request that has not finished.`, remedy: 'Give each request its own id.' });
      return;
    }
    // `everyRow` is a field of the worker protocol, not of the MCP tool: inspect_document then answers with the whole document at once.
    const everyRow = method === 'inspect_document' && params['everyRow'] === true;
    const toolParams = { ...params };
    if (everyRow) delete toolParams['everyRow'];
    const parsed = tool.schema.safeParse(toolParams);
    if (!parsed.success) {
      const { message: why, remedy } = describeValidationFailure(method, parsed.error.issues, params);
      fail(id, { code: 'E_VALIDATION', message: why, remedy });
      return;
    }
    const requested = message['timeoutMs'];
    const timeoutMs = typeof requested === 'number' && requested > 0 ? Math.min(requested, 24 * 3600 * 1000) : defaultTimeoutMs;
    const only = message['onlyRoots'];
    if (only !== undefined && !(Array.isArray(only) && only.every((dir) => typeof dir === 'string'))) {
      fail(id, { code: 'E_PROTOCOL', message: "'onlyRoots' must be a list of folders." });
      return;
    }
    const job = execute(id, method, parsed.data as Record<string, unknown>, timeoutMs, message['resultPath'], everyRow, only as string[] | undefined).finally(() => done.delete(job));
    done.add(job);
  };

  let resolveEnd: () => void = () => undefined;
  const inputEnded = new Promise<void>((resolve) => { resolveEnd = resolve; });
  const finishInput = (): void => resolveEnd();

  // Lines are cut from the bytes by hand: a line over the limit is skipped to its end, and the worker keeps reading.
  let chunks: Buffer[] = [];
  let size = 0;
  let skipping = false;
  options.input.on('data', (data: Buffer | string) => {
    let buf = typeof data === 'string' ? Buffer.from(data) : data;
    while (buf.length > 0) {
      const nl = buf.indexOf(0x0a);
      const piece = nl === -1 ? buf : buf.subarray(0, nl);
      if (!skipping) {
        size += piece.length;
        if (size > maxLineBytes) {
          skipping = true;
          chunks = [];
          size = 0;
          fail(null, { code: 'E_PROTOCOL', message: `A line is longer than ${maxLineBytes} bytes.`, remedy: 'Send large data as a file path (filePath, path) instead of inside the line.' });
        } else chunks.push(piece);
      }
      if (nl === -1) break;
      if (skipping) skipping = false;
      else {
        const text = Buffer.concat(chunks).toString('utf8').trim();
        if (text) handle(text);
      }
      chunks = [];
      size = 0;
      buf = buf.subarray(nl + 1);
    }
  });
  options.input.on('end', finishInput);
  options.input.on('close', finishInput);
  options.input.on('error', finishInput);

  await inputEnded;
  shuttingDown = true;
  // Requests that were already accepted finish (or reach their time limit) before the documents are closed.
  while (done.size > 0 || working.size > 0) await Promise.allSettled([...done, ...working]);
  if (options.keepSessions !== true) {
    try {
      store.clear();
    } catch {
      /* a store that cannot be cleared is dropped with the process */
    }
  }
  ended = true;
  return 0;
}
