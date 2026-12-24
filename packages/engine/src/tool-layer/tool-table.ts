/**
 * The table of the 22 tools: for each name, the Zod schema of its parameters and the handler that runs it on a session store.
 *
 * One table serves every surface of the tools: the MCP server, the stdio worker (and with it the Python SDK), the HTTP server and the
 * TypeScript toolkit. A surface checks a call against `schema`, runs `handler`, and adds what is its own (a wire format, a folder policy).
 */
import { z } from 'zod';
import { operationJsonSchema } from '../operation-fields';
import type { McpSessionStore } from './lib/session-store';
import {
  CloseDocumentSchema, ExecuteBatchSchema, ExportOriginalDocumentSchema, GetDocumentHistorySchema, GetStatsSchema, ImportDocumentSchema, InspectDocumentSchema,
  NormalizeDocumentSchema, OpenDocumentSchema, PreviewRevertSchema, RedoDocumentSchema, RestoreOriginalDocumentSchema, RevertDocumentSchema, SanitizeDocumentSchema,
  SaveDocumentSchema, SearchContentSchema, ValidateDocumentSchema, GIT_HISTORY_HANDLERS, LEAN6_HANDLERS,
} from './lib/mcp-tool-adapter';
import { ExportDocumentSchema, handleExportDocument } from './tools/export';
import { VisualInspectSchema, handleVisualInspect } from './tools/visual';
import { NewDocumentSchema, handleNewDocument } from './tools/new-document';
import { shownResult } from './lib/mcp/errors';
import { DescribeOperationSchema, handleDescribeOperation } from './tools/describe-operation';
import { ComposeDocumentSchema, handleComposeDocument } from './tools/compose-document';
import { handleGetStats, handleImportDocument, handleNormalizeDocument, handleSanitizeDocument, handleValidateDocument } from './lib/mcp/handlers/parity';

export type Handler = (store: McpSessionStore, args: unknown) => Promise<unknown>;
export interface Tool { schema: z.ZodType; handler: Handler }

const asSchema = (schema: unknown): z.ZodType => (schema instanceof z.ZodType ? schema : z.object(schema as z.ZodRawShape));

/** Every tool that the MCP server serves, by name. A test compares this list with the server's. */
export function toolTable(): Record<string, Tool> {
  const t = (schema: unknown, handler: Handler): Tool => ({ schema: asSchema(schema), handler: async (store, args) => shownResult(await handler(store, args)) });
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

/** The names of the tools, in the order of the table. */
export function toolNames(): string[] {
  return Object.keys(toolTable());
}

/** The edit distance of two short strings. */
function distance(a: string, b: string): number {
  const row = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i += 1) {
    let diagonal = row[0];
    row[0] = i;
    for (let j = 1; j <= b.length; j += 1) {
      const above = row[j];
      row[j] = Math.min(row[j] + 1, row[j - 1] + 1, diagonal + (a[i - 1] === b[j - 1] ? 0 : 1));
      diagonal = above;
    }
  }
  return row[b.length];
}

/** The required key that a wrong key most likely stands for: one that it starts with, or that is a small edit away from it. */
function likelyKey(wrong: string, missing: readonly string[]): string | undefined {
  const w = wrong.toLowerCase();
  return missing.find((m) => m.length >= 2 && (w.startsWith(m.toLowerCase()) || m.toLowerCase().startsWith(w))) ?? missing.find((m) => distance(w, m.toLowerCase()) <= 2);
}

/** The field names that an operation of `input` at `path` may have: those of its action, when `path` names an item of `operations`. */
function knownKeys(input: unknown, path: readonly PropertyKey[]): string[] {
  if (path.length !== 2 || path[0] !== 'operations' || typeof path[1] !== 'number') return [];
  const op = (input as { operations?: unknown[] } | undefined)?.operations?.[path[1]];
  const action = typeof op === 'object' && op !== null ? (op as { action?: unknown }).action : undefined;
  const properties = typeof action === 'string' ? (operationJsonSchema(action)?.properties as Record<string, unknown> | undefined) : undefined;
  return properties ? Object.keys(properties) : [];
}

/** The operation at `path` when `path` names an item of `operations`. */
function operationAt(input: unknown, path: readonly PropertyKey[]): Record<string, unknown> | undefined {
  if (path.length !== 2 || path[0] !== 'operations' || typeof path[1] !== 'number') return undefined;
  const op = (input as { operations?: unknown[] } | undefined)?.operations?.[path[1]];
  return typeof op === 'object' && op !== null && !Array.isArray(op) ? (op as Record<string, unknown>) : undefined;
}

/** The operation at `path` (an item of `operations`) as JSON with `wrong` renamed to `right`, or `undefined` when it cannot be done or is too long to show. */
function renamedOperation(input: unknown, path: readonly PropertyKey[], wrong: string, right: string): string | undefined {
  const op = operationAt(input, path);
  if (op === undefined || !(wrong in op) || right in op) return undefined;
  const fixed: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(op)) fixed[k === wrong ? right : k] = v;
  const text = JSON.stringify(fixed);
  return text.length <= 600 ? text : undefined;
}

/**
 * The message and the remedy for parameters that failed the schema. When an object holds a key that the schema does not know, the remedy names the key it
 * most likely stands for ("textassistant" for "text"): one that is required and missing, or, in an operation, a field of its action. A model that
 * garbled a key then repairs it in one step. `input` is the call's parameters, which tell the action of an operation.
 */
export function describeValidationFailure(tool: string, issues: readonly z.core.$ZodIssue[], input?: unknown): { message: string; remedy: string } {
  const message = issues.map((i) => `${i.path.join('.') || 'params'}: ${i.message}`).join('; ');
  const hints: string[] = [];
  for (const issue of issues) {
    if (issue.code !== 'unrecognized_keys') continue;
    const here = issue.path.join('.');
    const missing = issues
      .filter((i) => i.code === 'invalid_type' && i.path.length === issue.path.length + 1 && i.path.slice(0, -1).join('.') === here && /received undefined/.test(i.message))
      .map((i) => String(i.path[i.path.length - 1]));
    const candidates = [...new Set([...missing, ...knownKeys(input, issue.path)])].filter((k) => !(issue.keys as string[]).includes(k));
    for (const key of issue.keys) {
      const likely = likelyKey(key, missing) ?? likelyKey(key, candidates);
      if (!likely) continue;
      hints.push(`"${key}" is not a parameter of ${here || 'the call'}; did you mean "${likely}"?`);
      // A key that begins with a known one and goes on ("textApril 14") is the key and its value written together: say what to send.
      // Only when the key has no value of its own: with a value, the rest of the key is noise, and the repaired operation below says what to send.
      const value = operationAt(input, issue.path)?.[key];
      const empty = value === undefined || value === null || (typeof value === 'string' && value.trim() === '');
      const joined = empty && key.length > likely.length && key.toLowerCase().startsWith(likely.toLowerCase()) ? key.slice(likely.length).trim() : '';
      if (joined) hints.push(`If ${JSON.stringify(joined)} is the value, send ${JSON.stringify({ [likely]: joined })} as a key and its value.`);
      // The operation with the key renamed, ready to send again: a model that writes a key wrong again and again can copy this one.
      const fixed = renamedOperation(input, issue.path, key, likely);
      if (fixed) hints.push(`Send the operation as ${fixed}.`);
    }
  }
  const check = `Check the parameters of ${tool} against the tool schema.`;
  return { message, remedy: hints.length > 0 ? `${hints.join(' ')} ${check}` : check };
}

/** The error of a tool result that says `ok: false`, as `{ code, message, remedy?, details? }`: what is not one of those goes along as `details`. */
export interface ToolErrorBody { code: string; message: string; remedy?: string; maybeApplied?: boolean; details?: Record<string, unknown> }

export function toolErrorBody(result: Record<string, unknown>): ToolErrorBody {
  const code = typeof result['code'] === 'string' ? result['code'] : 'E_FAILED';
  const message = typeof result['message'] === 'string' ? result['message'] : typeof result['error'] === 'string' ? result['error'] : 'The tool failed.';
  const remedy = typeof result['remedy'] === 'string' ? result['remedy'] : undefined;
  // The rest of the result (a failed batch's errors with their operation index, rollbackTriggered, a validation
  // refusal's errorCount and errors) goes along as details, so a client can say which operation failed and why.
  const details = Object.fromEntries(Object.entries(result).filter(([key]) => !['ok', 'code', 'message', 'error', 'remedy'].includes(key)));
  return { code, message, ...(remedy ? { remedy } : {}), ...(Object.keys(details).length > 0 ? { details } : {}) };
}
