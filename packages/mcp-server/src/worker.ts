/**
 * The worker: the same tools as the MCP server, over standard input and output as JSON lines.
 *
 * A program that is not an MCP client (a Python or .NET host, a test harness) starts `astra --stdio-worker` once and sends one JSON object per line.
 * Parsed documents stay in memory between requests, so a request costs no start-up. The protocol is written in `docs/worker-protocol.md`; this file
 * is the whole implementation of it. Standard output carries protocol lines only; logs go to standard error.
 */
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import type { Readable, Writable } from 'stream';
import { z } from 'zod';
import { canonicalizeForAsset, isPathInsideDir, extraRootsSetting, withExtraRoots } from '@attentionform/astra-engine/internal';
import { createMcpSessionStore, getMcpAllowedRoots, type McpSessionStore } from '@attentionform/astra-engine/internal/tool-layer/lib/session-store';
import { showHostPathsInErrors } from '@attentionform/astra-engine/internal/tool-layer/lib/mcp/errors';
import {
  CloseDocumentSchema, ExecuteBatchSchema, ExportOriginalDocumentSchema, GetDocumentHistorySchema, GetStatsSchema, ImportDocumentSchema, InspectDocumentSchema,
  NormalizeDocumentSchema, OpenDocumentSchema, PreviewRevertSchema, RedoDocumentSchema, RestoreOriginalDocumentSchema, RevertDocumentSchema, SanitizeDocumentSchema,
  SaveDocumentSchema, SearchContentSchema, ValidateDocumentSchema, GIT_HISTORY_HANDLERS, LEAN6_HANDLERS,
} from '@attentionform/astra-engine/internal/tool-layer/lib/mcp-tool-adapter';
import { ExportDocumentSchema, handleExportDocument } from '@attentionform/astra-engine/internal/tool-layer/tools/export';
import { VisualInspectSchema, handleVisualInspect } from '@attentionform/astra-engine/internal/tool-layer/tools/visual';
import { NewDocumentSchema, handleNewDocument } from '@attentionform/astra-engine/internal/tool-layer/tools/new-document';
import { DescribeOperationSchema, handleDescribeOperation } from '@attentionform/astra-engine/internal/tool-layer/tools/describe-operation';
import { ComposeDocumentSchema, handleComposeDocument } from '@attentionform/astra-engine/internal/tool-layer/tools/compose-document';
import { handleGetStats, handleImportDocument, handleNormalizeDocument, handleSanitizeDocument, handleValidateDocument } from '@attentionform/astra-engine/internal/tool-layer/lib/mcp/handlers/parity';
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

export type Handler = (store: McpSessionStore, args: unknown) => Promise<unknown>;
export interface Tool { schema: z.ZodType; handler: Handler }

const asSchema = (schema: unknown): z.ZodType => (schema instanceof z.ZodType ? schema : z.object(schema as z.ZodRawShape));

/** Every tool that the MCP server serves, by name. A test compares this list with the server's. */
export function toolTable(): Record<string, Tool> {
  const t = (schema: unknown, handler: Handler): Tool => ({ schema: asSchema(schema), handler });
  return {
    open_document: t(OpenDocumentSchema, (s, a) => LEAN6_HANDLERS.open_document(s, a)),
    inspect_document: t(InspectDocumentSchema, (s, a) => LEAN6_HANDLERS.inspect_document(s, a)),
    search_content: t(SearchContentSchema, (s, a) => LEAN6_HANDLERS.search_content(s, a)),
    execute_batch: t(ExecuteBatchSchema, (s, a) => LEAN6_HANDLERS.execute_batch(s, a)),
    save_document: t(SaveDocumentSchema, (s, a) => LEAN6_HANDLERS.save_document(s, a)),
    close_document: t(CloseDocumentSchema, (s, a) => LEAN6_HANDLERS.close_document(s, a)),
    new_document: t(NewDocumentSchema, (s, a) => handleNewDocument(s, a)),
    compose_document: t(ComposeDocumentSchema, (s, a) => handleComposeDocument(s, a)),
    export_document: t(ExportDocumentSchema, (s, a) => handleExportDocument(s, a)),
    visual_inspect: t(VisualInspectSchema, (s, a) => handleVisualInspect(s, a)),
    export_original_document: t(ExportOriginalDocumentSchema, (s, a) => GIT_HISTORY_HANDLERS.export_original_document(s, a)),
    restore_original_document: t(RestoreOriginalDocumentSchema, (s, a) => GIT_HISTORY_HANDLERS.restore_original_document(s, a)),
    get_document_history: t(GetDocumentHistorySchema, (s, a) => GIT_HISTORY_HANDLERS.get_document_history(s, a)),
    preview_revert: t(PreviewRevertSchema, (s, a) => GIT_HISTORY_HANDLERS.preview_revert(s, a)),
    revert_document: t(RevertDocumentSchema, (s, a) => GIT_HISTORY_HANDLERS.revert_document(s, a)),
    redo_document: t(RedoDocumentSchema, (s, a) => GIT_HISTORY_HANDLERS.redo_document(s, a)),
    validate_document: t(ValidateDocumentSchema, (s, a) => handleValidateDocument(s, a)),
    get_stats: t(GetStatsSchema, (s, a) => handleGetStats(s, a)),
    sanitize_document: t(SanitizeDocumentSchema, (s, a) => handleSanitizeDocument(s, a)),
    normalize_document: t(NormalizeDocumentSchema, (s, a) => handleNormalizeDocument(s, a)),
    import_document: t(ImportDocumentSchema, (s, a) => handleImportDocument(s, a)),
    describe_operation: t(DescribeOperationSchema, (s, a) => handleDescribeOperation(s, a)),
  };
}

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

interface ErrorBody { code: string; message: string; remedy?: string; maybeApplied?: boolean; details?: Record<string, unknown> }
interface Running { cancel: (code: 'E_CANCELLED') => void }

const isRecord = (v: unknown): v is Record<string, unknown> => typeof v === 'object' && v !== null && !Array.isArray(v);

/** The error body of a tool result that says `ok: false`, in the shape of the protocol. */
function errorOf(result: Record<string, unknown>): ErrorBody {
  const code = typeof result['code'] === 'string' ? result['code'] : 'E_FAILED';
  const message = typeof result['message'] === 'string' ? result['message'] : typeof result['error'] === 'string' ? result['error'] : 'The tool failed.';
  const remedy = typeof result['remedy'] === 'string' ? result['remedy'] : undefined;
  // The rest of the result (a failed batch's errors with their operation index, rollbackTriggered, a validation
  // refusal's errorCount and errors) goes along as details, so a client can say which operation failed and why.
  const details = Object.fromEntries(Object.entries(result).filter(([key]) => !['ok', 'code', 'message', 'error', 'remedy'].includes(key)));
  return { code, message, ...(remedy ? { remedy } : {}), ...(Object.keys(details).length > 0 ? { details } : {}) };
}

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
    fs.writeFileSync(target, text, { mode: 0o600 });
    return { type: 'response', id, ok: true, resultPath: target, bytes };
  };

  const execute = (id: string | number, method: string, params: Record<string, unknown>, timeoutMs: number, resultPath: unknown): Promise<void> => {
    const tool = tools[method];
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
          const raw = await (scoped
            ? withExtraRoots([...extraRootsSetting().split(path.delimiter).filter(Boolean), ...scoped], path.delimiter, () => tool.handler(store, params))
            : tool.handler(store, params));
          if (options.extraRoots && options.sessionRoots && isRecord(raw)) {
            if (typeof raw['sessionId'] === 'string' && (method === 'open_document' || method === 'new_document')) options.sessionRoots.set(raw['sessionId'], options.extraRoots);
            if (method === 'close_document' && asked !== undefined) options.sessionRoots.delete(asked);
          }
          if (isRecord(raw) && raw['ok'] === false) settle({ type: 'response', id, ok: false, error: errorOf(raw) });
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
      default:
    }
    const tool = tools[method];
    if (!tool) {
      fail(id, { code: 'E_METHOD', message: `Unknown method '${method}'.`, remedy: `Use one of: hello, ping, tools, cancel, shutdown, ${Object.keys(tools).join(', ')}.` });
      return;
    }
    if (running.has(keyOf(id))) {
      fail(id, { code: 'E_PROTOCOL', message: `The id '${id}' is already in use by a request that has not finished.`, remedy: 'Give each request its own id.' });
      return;
    }
    const parsed = tool.schema.safeParse(params);
    if (!parsed.success) {
      fail(id, { code: 'E_VALIDATION', message: parsed.error.issues.map((i) => `${i.path.join('.') || 'params'}: ${i.message}`).join('; '), remedy: `Check the parameters of ${method} against the MCP tool schema.` });
      return;
    }
    const requested = message['timeoutMs'];
    const timeoutMs = typeof requested === 'number' && requested > 0 ? Math.min(requested, 24 * 3600 * 1000) : defaultTimeoutMs;
    const job = execute(id, method, parsed.data as Record<string, unknown>, timeoutMs, message['resultPath']).finally(() => done.delete(job));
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
