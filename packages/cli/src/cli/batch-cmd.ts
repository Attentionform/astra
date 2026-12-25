import * as fsp from 'fs/promises';
import { styleReport, type StyleLine } from './style-report';
import * as path from 'path';
import { assertBatchHistoryWritable, extrasRecord, hasHistorySidecar, recordBatchRevision, refuseWhenHistoryBusy, trackedExtras } from './history-support';
import { judgeGate, refuses, introducedText, toleratedFields, toleratedNote, type ToleratedVerdict } from './baseline-gate';
import { type DocumentAST, DocxParser, OperationEngine, getEngineRemedy, type DryRunPreview, type StyleGuideConfig, documentPlaceholderNames, fillDataPlaceholders, DATA_PLACEHOLDER } from '@attentionform/astra-engine/internal';
import { BASELINE_MAX_ERRORS, operationActions, operationJsonSchema, BatchOperationsSchema, operationExamples, applyDocumentIdentity, operationIssueRemedy, commitStateIfDiffersFromHead, getDuplicateParaIdPolicy, chartHoleSizeSchemaRemedy, chartTypeSchemaRemedy, packageNotes, summarizeStyleGuide, collectAstIdTexts, createdIdsAsSaved, remedyAt } from '@attentionform/astra-engine/internal';
import { CLI_NAME, EXIT_FAIL, EXIT_OK, type GlobalOpts, formatNormalizedInline, mergeNormalized, previewNormalizedForDisplay, print, printJson, printStderr, readEngineNormalized, readParserNormalizations, stringifyJsonPayload } from './output';
import { classifyFileReadError, cleanCliMessage, extractEngineRemedy, failWithCode, inferBatchCode, readErrRemedyProp, remedyForPostBatchValidation, rewriteMcpRemedies, withGatedEngineOutput, type KnownCliCode, splitRemedy } from './errors';
import { hasHelpFlag, printCommandHelp, usage } from './usage';
import { type ZipCeilingOverrides, clearDocumentBody, macroFlagsUsageError, macroOptsFromFlags, macroOutputRefusal, macroStripNameRefusal, parseMaxRatioFlag, parseMaxUncompressedBytesFlag, readDocx, readStdinText, withReproducibleEnv, withAuthorEnv, withZipCeilingEnv, writeDocx } from './io';
import { allowedDirError, resolveNamedGuide } from './named-files';
import { projectDefaults } from './config-cmd';

/** Where to see an example of every action; added to the hints for an operation that the schema gate refused. */
const BATCH_SCHEMA_POINTER = `Run \`${CLI_NAME} batch --schema\` for an example of each action, or \`${CLI_NAME} help batch <action>\` for one action.`;

/**
 * The examples of `batch --schema`: one for each variant of each operation, from the engine's operation reference, and the two that only the
 * command line has (a heading, which the engine schema does not list, and `clearDoc`).
 */
export function batchSchemaPayload(): Record<string, unknown> {
  return {
    $comment: 'Replace <nodeId>, <otherNodeId>, <tableNodeId> and the other <...Id> placeholders with ids from `astra inspect`. CLI-only ops are marked [cli]. Image width and height are in EMU (914400 per inch).',
    ...operationExamples(),
    insert_heading_cli: { action: 'insert', type: 'heading', anchor: '<nodeId>', position: 'after', level: 1, text: 'Section title' },
    clearDoc_cli: { action: 'clearDoc' },
  };
}

export interface OpsFile {
  operations: unknown[];
  sequential?: boolean;
  maxRatio?: number;
  maxUncompressedBytes?: number;
}

/** The keys an ops file may have besides a bare array. */
const OPS_FILE_KEYS = ['operations', 'sequential', 'maxRatio', 'maxUncompressedBytes'] as const;

export function parseOpsFile(raw: string): OpsFile {
  let parsed: unknown;
  try {
    parsed = JSON.parse(raw);
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    throw new Error(
      `E_VALIDATION: ops file is not valid JSON: ${msg}. Remedy: pass a bare operations array or { "operations": [ ... ] } as valid JSON.`
    );
  }
  if (Array.isArray(parsed)) return { operations: parsed };
  if (typeof parsed === 'object' && parsed !== null && Array.isArray((parsed as { operations?: unknown }).operations)) {
    // A key the command does not read would be ignored, and the batch would run without what the file asked for.
    const unknown = Object.keys(parsed).filter((key) => !(OPS_FILE_KEYS as readonly string[]).includes(key));
    if (unknown.length > 0) {
      throw new Error(
        `E_VALIDATION: ops file has ${unknown.map((k) => `"${k}"`).join(', ')}, which batch does not read. Remedy: the ops file may hold ${OPS_FILE_KEYS.join(', ')}; ` +
          'image folders come from --allowed-dir, and a batch with a failed operation is always rolled back.'
      );
    }
    return parsed as OpsFile;
  }
  throw new Error(
    'E_VALIDATION: ops file must be a bare operations array or { "operations": [ ... ] }. Remedy: pass { "operations": [{ "action": "replace", "target": "<nodeId>", "text": "..." }], "sequential": true }.'
  );
}

/** `batch --schema <action>`: every field of one action, from the schema that checks the operations. */
function printActionSchema(out: GlobalOpts, action: string): number {
  // The two operations that only the command line has are not in the engine schema.
  const cliOnly: Record<string, Record<string, unknown>> = {
    clearDoc: { type: 'object', description: 'Command line only: empties the body of the document before the other operations run. Takes no other field.', properties: { action: { type: 'string', const: 'clearDoc' } }, required: ['action'], additionalProperties: false },
    heading: { type: 'object', description: 'Command line only: a heading paragraph. Use insert with type "paragraph" and params {style: "Heading 2"} in the engine API.', properties: { action: { type: 'string', const: 'insert' }, type: { type: 'string', enum: ['Heading1', 'Heading2', 'Heading3'] }, anchor: { type: 'string' }, position: { type: 'string', enum: ['before', 'after'] }, text: { type: 'string' } }, required: ['action', 'type', 'anchor', 'text'] },
  };
  const schema = operationJsonSchema(action) ?? cliOnly[action];
  if (!schema) {
    return usage(out, `batch --schema: unknown action "${action}". The actions are: ${[...operationActions(), 'clearDoc', 'heading'].join(', ')}.`);
  }
  if (out.json) console.log(stringifyJsonPayload({ ok: true, action, schema }));
  else console.log(stringifyJsonPayload(schema, 2));
  return EXIT_OK;
}

export function printBatchSchema(out: GlobalOpts, action?: string): number {
  if (action !== undefined) return printActionSchema(out, action);
  const payload = batchSchemaPayload();
  if (!out.json) console.log(stringifyJsonPayload(payload, 2));
  if (out.json) console.log(stringifyJsonPayload({ ok: true, schema: payload }));
  return EXIT_OK;
}

/**
 * Expand CLI-level op extensions before the engine schema gate:
 * - `insert type:heading level:1..3` -> `insert type:xml` carrying a
 *   Heading1..3 paragraph (the engine insert schema has no heading type, and
 *   this CLI must not grow engine-side edges — the rewrite keeps one op, one
 *   anchor, no extra ids).
 * - `{action:'clearDoc'}` (alias `clear-doc`) -> counted separately; the body
 *   reset itself runs via clearDocumentBody() before the remaining ops.
 */
export function expandCliOps(operations: unknown[]): { ops: unknown[]; clearCount: number } {
  const ops: unknown[] = [];
  let clearCount = 0;
  for (const raw of operations) {
    if (raw !== null && typeof raw === 'object' && !Array.isArray(raw)) {
      const rec = raw as Record<string, unknown>;
      if (rec.action === 'clearDoc' || rec.action === 'clear-doc') {
        const keys = Object.keys(rec);
        if (keys.length !== 1) {
          throw new Error(
            `E_VALIDATION: clearDoc takes no fields (got ${keys.join(',')}). Remedy: pass exactly { "action": "clearDoc" }.`
          );
        }
        clearCount += 1;
        continue;
      }
      if (rec.action === 'insert' && rec.type === 'heading') {
        const levelRaw = rec.level === undefined ? 1 : Number(rec.level);
        if (!Number.isInteger(levelRaw) || levelRaw < 1 || levelRaw > 3) {
          throw new Error(
            `E_VALIDATION: insert type:heading needs level 1..3 (got ${String(rec.level)}). Remedy: pass { "action": "insert", "type": "heading", "level": 1|2|3, "anchor": "<nodeId>", "position": "after", "text": "..." }.`
          );
        }
        if (typeof rec.anchor !== 'string' || rec.anchor.length === 0) {
          throw new Error(
            'E_VALIDATION: insert type:heading needs a string anchor. Remedy: re-inspect ids via `astra inspect` and pass { "action": "insert", "type": "heading", "anchor": "<nodeId>", "position": "after", "text": "..." }.'
          );
        }
        const position = rec.position === undefined ? 'after' : rec.position;
        if (position !== 'before' && position !== 'after') {
          throw new Error(
            `E_VALIDATION: insert type:heading needs position before|after (got ${String(rec.position)}). Remedy: pass position "before" or "after".`
          );
        }
        const text = rec.text === undefined ? '' : String(rec.text);
        // A heading is a paragraph with a heading style. Every other field of the operation (trackChanges, author,
        // date, expectedVersion, id) goes through, so a tracked heading is a tracked insertion and Reject All removes it.
        const { type: _type, level: _level, params: given, ...rest } = rec;
        void _type;
        void _level;
        const rewritten: Record<string, unknown> = {
          ...rest,
          action: 'insert',
          type: 'paragraph',
          position,
          text,
          params: { ...(given && typeof given === 'object' && !Array.isArray(given) ? (given as Record<string, unknown>) : {}), style: `Heading ${levelRaw}` },
        };
        ops.push(rewritten);
        continue;
      }
    }
    ops.push(raw);
  }
  return { ops, clearCount };
}

// ── Batch safety: --dry-run / --backup / --matrix ───────────────────────────
// Undo choice: a failed batch already rolls back in memory, but a successful
// batch keeps no persistent history across CLI invocations (that would need
// on-disk history — a redesign). Undo across runs is therefore the --backup
// snapshot: restore the .bak copy. Documented in `batch --help`.

export interface BackupState {
  /** Resolved backup path, or undefined when --backup was not given or this is a dry run. */
  path: string | undefined;
  done: boolean;
}

export interface BatchJob {
  opsFile: OpsFile;
  /** The input with this row's values in its `{{column}}` places; without a matrix, the input. */
  docx?: Buffer;
  target: string;
  rowLabel: string | undefined;
}

export interface RunBatchJobCtx {
  /** Values of a data row were already written into `docx`, so a batch without operations has something to write. */
  filled?: boolean;
  /** The input as it was read, where `docx` is a filled copy of it: --backup keeps this one. */
  original?: Buffer;
  /** The verb that the run is for, as the result line says it. */
  label?: string;
  file: string;
  docx: Buffer;
  opsFile: OpsFile;
  target: string;
  sequential: boolean | undefined;
  skipValidate: boolean;
  /** --strict: refuse every validator error, including errors the file already had. */
  strict: boolean;
  /** --no-history: do not record a history revision, even when the document has a history repository. */
  noHistory?: boolean;
  flagCeilings: ZipCeilingOverrides;
  dryRun: boolean;
  backupState: BackupState;
  rowLabel: string | undefined;
  reproducible: boolean | undefined;
  macroOpts: { allowMacros: true } | { stripMacros: true } | undefined;
  allowedDir?: string | undefined;
  /** Resolved --style-guide config (omitted = built-in defaults, byte-identical). */
  styleGuide?: StyleGuideConfig | undefined;
  /** Parser diagnostics of the resolved --style-guide (ride JSON styleWarnings). */
  styleGuideWarnings?: string[] | undefined;
}

export function resolveBackupPath(file: string, raw: string | undefined): string {
  if (raw !== undefined && raw.length > 0) return raw;
  return `${file}.bak.docx`;
}

/**
 * Snapshot the pre-batch input bytes before the first write. Returns an
 * exit code when the backup itself fails closed (target left untouched),
 * or undefined when the backup is done (or not requested / already done).
 */
export async function ensureBackupCopy(
  out: GlobalOpts,
  file: string,
  docx: Buffer,
  target: string,
  backupState: BackupState
): Promise<number | undefined> {
  const backupPath = backupState.path;
  if (backupPath === undefined || backupState.done) return undefined;
  const absBackup = path.resolve(backupPath);
  if (absBackup === path.resolve(file) || absBackup === path.resolve(target)) {
    return failWithCode(
      out,
      `E_VALIDATION: --backup path "${backupPath}" must differ from the input and the output (refusing to overwrite either).`,
      'E_VALIDATION',
      undefined,
      'pass a distinct backup path or bare --backup for the default <input>.bak.docx',
      backupPath
    );
  }
  try {
    await writeDocx(backupPath, docx);
  } catch (err: unknown) {
    const rawMsg = err instanceof Error ? err.message : String(err);
    return failWithCode(
      out,
      rawMsg,
      'E_IO',
      undefined,
      'check the backup directory is writable, then retry (nothing was written)',
      err
    );
  }
  backupState.done = true;
  print(out, `BACKUP ${file} -> ${backupPath}`);
  return undefined;
}

/** Characters that XML, and so a Word file, cannot hold. */
const NOT_IN_XML = /[\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;

interface CsvRecord {
  fields: string[];
  /** The line of the file that the record starts on. */
  line: number;
}

/**
 * CSV as spreadsheets read it. A double quote opens a quoted value only where the value starts, and `""` inside it is one
 * quote; elsewhere a quote is a character, such as an inch mark. A record with nothing in it is left out. Text after a
 * closing quote is refused, because guessing there can join two rows into one.
 */
function readCsv(raw: string, source: string): CsvRecord[] {
  const text = raw.replace(/\r\n?/g, '\n');
  const records: CsvRecord[] = [];
  let fields: string[] = [];
  let value = '';
  let quoted = false;
  let closed = false;
  let line = 1;
  let startedAt = 1;
  let openedAt = 1;
  const fail = (at: number, what: string): never => {
    throw new Error(`E_VALIDATION: matrix CSV "${source}" line ${at} ${what}`);
  };
  const endValue = () => {
    fields.push(value);
    value = '';
    closed = false;
  };
  const endRecord = () => {
    endValue();
    if (fields.some((field) => field.trim() !== '')) records.push({ fields, line: startedAt });
    fields = [];
  };
  for (let i = 0; i < text.length; i++) {
    const c = text[i]!;
    if (c === '\n') line++;
    if (quoted) {
      if (c !== '"') value += c;
      else if (text[i + 1] === '"') {
        value += '"';
        i++;
      } else {
        quoted = false;
        closed = true;
      }
    } else if (c === ',') {
      endValue();
    } else if (c === '\n') {
      endRecord();
      startedAt = line;
    } else if (closed) {
      if (c !== ' ' && c !== '\t') {
        fail(line, 'has text after the closing quote of a value. Remedy: put the whole value in quotes and write a quote inside it twice (""), then retry.');
      }
    } else if (c === '"' && value.trim() === '') {
      quoted = true;
      openedAt = line;
    } else {
      value += c;
    }
  }
  if (quoted) fail(openedAt, 'opens a quoted value that never ends (unterminated quote). Remedy: close the quote, or write a quote inside a value twice (""), then retry.');
  endRecord();
  const unfit = records.find((record) => record.fields.some((field) => NOT_IN_XML.test(field)));
  if (unfit) fail(unfit.line, 'holds a character that a Word file cannot hold (such as U+FFFE). Remedy: remove the character and retry.');
  return records;
}

/**
 * The --matrix file: the first record with content is the header, every later one is one data row (one row = one --out).
 */
export function parseMatrixCsv(raw: string, source: string): { headers: string[]; rows: Array<Record<string, string>> } {
  const read = readCsv(raw, source);
  const records = read.map((record) => record.fields);
  if (records.length === 0) {
    throw new Error(
      `E_VALIDATION: matrix CSV "${source}" is empty. Remedy: pass a CSV whose first line is a header row (e.g. name,company) followed by one data row per output.`
    );
  }
  if (records[0]!.length === 1 && records[0]![0]!.includes(';')) {
    throw new Error(
      `E_VALIDATION: matrix CSV "${source}" separates its values with semicolons. Remedy: save it as a comma-separated CSV and retry.`
    );
  }
  const headers = (records[0] as string[]).map((h) => h.trim());
  headers.forEach((h, i) => {
    if (h.length === 0) {
      throw new Error(
        `E_VALIDATION: matrix CSV "${source}" header column ${i + 1} is empty. Remedy: name every header column (e.g. name,company) and retry.`
      );
    }
  });
  const dupes = headers.filter((h, i) => headers.indexOf(h) !== i);
  if (dupes.length > 0) {
    throw new Error(
      `E_VALIDATION: matrix CSV "${source}" has a duplicate header "${dupes[0]}". Remedy: keep header names unique and retry.`
    );
  }
  if (records.length === 1) {
    throw new Error(
      `E_VALIDATION: matrix CSV "${source}" has a header but no data rows. Remedy: add one data row per output and retry.`
    );
  }
  const rows: Array<Record<string, string>> = [];
  for (let r = 1; r < records.length; r++) {
    const fields = records[r] as string[];
    if (fields.length !== headers.length) {
      throw new Error(
        `E_VALIDATION: matrix CSV "${source}" row ${r} (line ${read[r]!.line}) has ${fields.length} fields but the header has ${headers.length}. Remedy: give every row exactly ${headers.length} comma-separated values and retry.`
      );
    }
    const row: Record<string, string> = {};
    headers.forEach((h, i) => {
      row[h] = fields[i] as string;
    });
    rows.push(row);
  }
  return { headers, rows };
}

/**
 * Literal {{var}} substitution: header names only, single pass over the
 * original string (values are never re-scanned), no expressions,
 * conditionals, loops, or filters. Unknown names fail closed.
 */
export const MATRIX_VAR_RE = DATA_PLACEHOLDER;

export function substituteMatrixString(template: string, row: Record<string, string>, ctx: string): string {
  return template.replace(MATRIX_VAR_RE, (_match, key: string) => {
    if (!Object.prototype.hasOwnProperty.call(row, key)) {
      throw new Error(
        `E_VALIDATION: ${ctx} references {{${key}}} but the CSV has no column "${key}". Remedy: add the column to the header row or drop the placeholder (literal {{var}} scope: header names only).`
      );
    }
    return row[key] as string;
  });
}

/**
 * A value in a file name stays a file name: separators, and `.` or `..` alone, would choose another folder. Returns the
 * row to use for --out and a note for each value that changed.
 */
function rowForFileName(row: Record<string, string>, template: string, ctx: string): { row: Record<string, string>; notes: string[] } {
  const safe: Record<string, string> = { ...row };
  const notes: string[] = [];
  for (const [, key] of template.matchAll(MATRIX_VAR_RE)) {
    const value = key === undefined ? undefined : row[key];
    if (value === undefined || safe[key!] !== value) continue;
    // eslint-disable-next-line no-control-regex
    const cleaned = value.replace(/[/\\:\u0000-\u001f]/g, '-').replace(/^\s*\.{1,2}\s*$/, '-');
    if (cleaned === value) continue;
    safe[key!] = cleaned;
    notes.push(`note: ${ctx}: {{${key}}} holds "${value}", which cannot be part of a file name; the file name uses "${cleaned}"`);
  }
  return { row: safe, notes };
}

export function substituteMatrixVars(value: unknown, row: Record<string, string>, ctx: string): unknown {
  if (typeof value === 'string') return substituteMatrixString(value, row, ctx);
  if (Array.isArray(value)) return value.map((v) => substituteMatrixVars(v, row, ctx));
  if (value !== null && typeof value === 'object') {
    return Object.fromEntries(
      Object.entries(value as Record<string, unknown>).map(([k, v]) => [k, substituteMatrixVars(v, row, ctx)])
    );
  }
  return value;
}

export function truncLine(text: string, max: number): string {
  const flat = String(text).replace(/\s+/g, ' ');
  return flat.length > max ? `${flat.slice(0, max - 3)}...` : flat;
}

/** Unified diff of the affected nodes (changed nodes only). */
export function renderUnifiedDiff(preview: DryRunPreview[]): string {
  const lines: string[] = [];
  for (const p of preview) {
    if (p.before === p.after) continue;
    lines.push(`--- a/${p.nodeId} (before)`);
    lines.push(`+++ b/${p.nodeId} (after)`);
    if (p.before !== null) {
      for (const ln of p.before.split('\n')) lines.push(`- ${truncLine(ln, 1000)}`);
    }
    if (p.after !== null) {
      for (const ln of p.after.split('\n')) lines.push(`+ ${truncLine(ln, 1000)}`);
    }
  }
  return lines.join('\n');
}

/** Human + --json report for a successful dry run (writes nothing). */
export interface UnresolvedItem { kind: string; count: number; reason: string; nodeId?: string; revisionId?: string }

/** What an accept or reject did, from the engine result: counts, the revisions it left, and one line that names them. */
function revisionResolutionOf(res: unknown): { resolved: number; stuck: number; summary: string; remedy?: string; report: { resolved: number; unresolved: UnresolvedItem[] } } | undefined {
  const value = (res as { revisionResolution?: { resolved?: number; unresolved?: UnresolvedItem[] } }).revisionResolution;
  if (!value) return undefined;
  const unresolved = Array.isArray(value.unresolved) ? value.unresolved : [];
  const stuck = unresolved.reduce((sum, item) => sum + (item.count ?? 1), 0);
  const shown = unresolved
    .slice(0, 5)
    .map((item) => `${item.kind} x${item.count ?? 1}${item.nodeId ? ` at ${item.nodeId}` : ''} (${item.reason})`)
    .join('; ');
  const more = unresolved.length > 5 ? `; and ${unresolved.length - 5} more` : '';
  const remedy = (res as { revisionsRemedy?: unknown }).revisionsRemedy;
  return {
    resolved: value.resolved ?? 0,
    stuck,
    summary: `${stuck} revision(s) could not be resolved and are still in the file: ${shown}${more}. Resolve them in Word, or edit the named paragraphs so the revision no longer applies.`,
    ...(typeof remedy === 'string' ? { remedy } : {}),
    report: { resolved: value.resolved ?? 0, unresolved },
  };
}

function reportDryRun(
  out: GlobalOpts,
  args: {
    file: string;
    target: string;
    appliedCount: number;
    cleared: number;
    preview: DryRunPreview[];
    normalized: string[];
    rowLabel: string | undefined;
    possiblyStaleBodyRefs?: { nodeId: string; preview: string }[];
  }
): void {
  const { file, target, appliedCount, cleared, preview, normalized, rowLabel } = args;
  const staleRefs = Array.isArray(args.possiblyStaleBodyRefs)
    ? args.possiblyStaleBodyRefs.filter(
        (v): v is { nodeId: string; preview: string } =>
          typeof v === 'object' &&
          v !== null &&
          typeof (v as { nodeId?: unknown }).nodeId === 'string' &&
          typeof (v as { preview?: unknown }).preview === 'string'
      )
    : [];
  const rowSuffix = rowLabel !== undefined ? ` [${rowLabel}]` : '';
  const changed = preview.filter((p) => p.before !== p.after);
  print(
    out,
    `DRY-RUN OK ${file} -> ${target} (would apply=${appliedCount}${cleared > 0 ? ` cleared=${cleared}` : ''} affected=${preview.length} would-be ${formatNormalizedInline(normalized)}${rowSuffix}, writes nothing)`
  );
  for (const p of preview) {
    if (p.before === null) print(out, `affected ${p.nodeId}: (new) "${truncLine(p.after ?? '', 120)}"`);
    else if (p.after === null) print(out, `affected ${p.nodeId}: "${truncLine(p.before, 120)}" -> (deleted)`);
    else if (p.before !== p.after) {
      print(out, `affected ${p.nodeId}: "${truncLine(p.before, 120)}" -> "${truncLine(p.after, 120)}"`);
    } else print(out, `affected ${p.nodeId}: (no text change)`);
  }
  for (const n of normalized) print(out, `would-be normalize: ${truncLine(n, 500)}`);
  for (const s of staleRefs) print(out, `possibly-stale ${s.nodeId}: "${truncLine(s.preview, 120)}"`);
  const diff = renderUnifiedDiff(preview);
  print(out, changed.length > 0 ? diff : '(no text changes)');
  printJson(out, {
    ok: true,
    dryRun: true,
    file,
    output: target,
    appliedCount,
    cleared,
    affected: preview,
    normalized,
    diff,
    ...(staleRefs.length > 0 ? { possiblyStaleBodyRefs: staleRefs } : {}),
    ...(rowLabel !== undefined ? { row: rowLabel } : {}),
  });
}

/** `replace`, `append` and `fill`: the operations are built from the document that was read; a number is the exit code of a command that ends there. */
export interface BatchVerb {
  name: string;
  build: (parser: DocxParser, ast: DocumentAST) => OpsFile | number;
}

export async function cmdBatch(out: GlobalOpts, args: string[], verb?: BatchVerb): Promise<number> {
  if (args.includes('--schema')) {
    const next = args[args.indexOf('--schema') + 1];
    return printBatchSchema(out, next !== undefined && !next.startsWith('-') ? next : undefined);
  }
  if (hasHelpFlag(args)) return printCommandHelp(out, 'batch');
  let file: string | undefined;
  let opsPath: string | undefined;
  let outPath: string | undefined;
  let sequential: boolean | undefined;
  let skipValidate = false;
  let strict = false;
  let noHistory = false;
  let maxRatioRaw: string | undefined;
  let maxBytesRaw: string | undefined;
  let targetTextRaw: string | undefined;
  let appendRaw: string | undefined;
  let dryRun = false;
  let force = false;
  let backupGiven = false;
  let backupRaw: string | undefined;
  let matrixRaw: string | undefined;
  let reproducible: boolean | undefined;
  let noReproducible = false;
  let author: string | undefined;
  let allowMacros = false;
  let stripMacros = false;
  let allowedDirRaw: string | undefined;
  let styleGuideRaw: string | undefined;
  let stream = false;
  let onErrorRaw: string | undefined;
  let maxErrorsRaw: string | undefined;
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a === '--out') outPath = args[++i];
    else if (a === '--sequential') sequential = true;
    else if (a === '--no-sequential') sequential = false;
    else if (a === '--no-validate') skipValidate = true;
    else if (a === '--strict') strict = true;
    else if (a === '--no-history') noHistory = true;
    else if (a === '--dry-run') dryRun = true;
    else if (a === '--force') force = true;
    else if (a === '--reproducible') reproducible = true;
    else if (a === '--no-reproducible') noReproducible = true;
    else if (a === '--author' || a.startsWith('--author=')) {
      const value = a === '--author' ? args[++i] : a.slice('--author='.length);
      if (value === undefined || value.trim().length === 0 || (a === '--author' && value.startsWith('-')) || value.trim().length > 128) {
        return usage(out, 'batch --author requires a name of 1 to 128 characters (the default author for tracked changes and comments that do not name one)');
      }
      author = value.trim();
    }
    else if (a === '--allow-macros') allowMacros = true;
    else if (a === '--strip-macros') stripMacros = true;
    else if (a === '--allowed-dir') {
      const next = args[i + 1];
      if (next === undefined || next.length === 0 || next.startsWith('-')) {
        return usage(out, 'batch --allowed-dir requires a value (directory holding image files for filePath inserts)');
      }
      allowedDirRaw = args[++i];
    } else if (a.startsWith('--allowed-dir=')) {
      const value = a.slice('--allowed-dir='.length);
      if (value.length === 0) {
        return usage(out, 'batch --allowed-dir requires a value (directory holding image files for filePath inserts)');
      }
      allowedDirRaw = value;
    }
    else if (a === '--style-guide') {
      const next = args[i + 1];
      if (next === undefined || next.length === 0 || next.startsWith('-')) {
        return usage(out, 'batch --style-guide requires a value (bundled guide name or path to a style-guide.md file)');
      }
      styleGuideRaw = args[++i];
    } else if (a.startsWith('--style-guide=')) {
      const value = a.slice('--style-guide='.length);
      if (value.length === 0) {
        return usage(out, 'batch --style-guide requires a value (bundled guide name or path to a style-guide.md file)');
      }
      styleGuideRaw = value;
    }
    else if (a === '--backup') {
      backupGiven = true;
      const nextBackup = args[i + 1];
      if (nextBackup !== undefined && nextBackup.length > 0 && !nextBackup.startsWith('-')) backupRaw = args[++i];
    } else if (a.startsWith('--backup=')) {
      backupGiven = true;
      backupRaw = a.slice('--backup='.length);
      if (backupRaw.length === 0) {
        return usage(out, 'batch --backup requires a path value or bare --backup for the default <input>.bak.docx');
      }
    } else if (a === '--matrix') {
      const nextMatrix = args[i + 1];
      if (nextMatrix === undefined || nextMatrix.length === 0 || nextMatrix.startsWith('-')) {
        return usage(out, 'batch --matrix requires a vars.csv value (e.g. --matrix vars.csv with --out "out-{{name}}.docx")');
      }
      matrixRaw = args[++i];
    } else if (a.startsWith('--matrix=')) {
      matrixRaw = a.slice('--matrix='.length);
      if (matrixRaw.length === 0) return usage(out, 'batch --matrix requires a vars.csv value (e.g. --matrix vars.csv)');
    } else if (a === '--target-text') {
      const next = args[i + 1];
      if (next === undefined) return usage(out, 'batch --target-text requires a value (text identifying exactly one node)');
      targetTextRaw = args[++i];
    } else if (a.startsWith('--target-text=')) targetTextRaw = a.slice('--target-text='.length);
    else if (a === '--append') {
      const next = args[i + 1];
      if (next === undefined) return usage(out, 'batch --append requires a value (text to write)');
      appendRaw = args[++i];
    } else if (a.startsWith('--append=')) appendRaw = a.slice('--append='.length);
    else if (a === '--max-ratio') maxRatioRaw = args[++i];
    else if (a.startsWith('--max-ratio=')) maxRatioRaw = a.slice('--max-ratio='.length);
    else if (a === '--stream') stream = true;
    else if (a === '--on-error') {
      const next = args[i + 1];
      if (next === undefined) return usage(out, 'batch --on-error requires abort|continue (default abort)');
      onErrorRaw = args[++i];
    } else if (a.startsWith('--on-error=')) onErrorRaw = a.slice('--on-error='.length);
    else if (a === '--max-errors') {
      const next = args[i + 1];
      if (next === undefined) return usage(out, 'batch --max-errors requires a non-negative integer (default 10; 0 disables the breaker)');
      maxErrorsRaw = args[++i];
    } else if (a.startsWith('--max-errors=')) maxErrorsRaw = a.slice('--max-errors='.length);
    else if (a === '--max-uncompressed-bytes') maxBytesRaw = args[++i];
    else if (a.startsWith('--max-uncompressed-bytes=')) maxBytesRaw = a.slice('--max-uncompressed-bytes='.length);
    else if (a.startsWith('--')) return usage(out, `batch: unknown flag "${a}"`);
    else if (!file) file = a;
    else if (!opsPath) opsPath = a;
    else return usage(out, 'batch takes exactly <docx> <ops.json>');
  }
  // Shortcut mode: text-addressed single edit, no ops file, no node ids.
  // Both shortcuts synthesize canonical ops that flow through the identical
  // downstream path below (CLI extensions, schema gate, engine rollback,
  // post-batch validation, exit 0/1/2) — only ops acquisition differs.
  const shortcut = targetTextRaw !== undefined || appendRaw !== undefined || verb !== undefined;
  if (targetTextRaw !== undefined && targetTextRaw.trim() === '') {
    return usage(out, 'batch --target-text requires a non-empty value (text identifying exactly one node)');
  }
  if (appendRaw === undefined && targetTextRaw !== undefined) {
    return usage(out, 'batch --target-text requires --append <replacement text> (e.g. `astra batch doc.docx --target-text "teh wrod" --append "the word"`)');
  }
  if (shortcut && opsPath !== undefined) {
    return usage(out, 'batch --target-text/--append cannot be combined with an <ops.json|-> argument (pass one or the other)');
  }
  if (!file || (!opsPath && !shortcut && matrixRaw === undefined)) return usage(out, 'batch requires <docx> <ops.json>');
  if (allowMacros && stripMacros) return usage(out, macroFlagsUsageError());
  if (reproducible === true && noReproducible === true) return usage(out, 'batch --reproducible and --no-reproducible cannot be combined (deterministic is the default; use --no-reproducible to restore wall-clock)');
  const effectiveReproducible: boolean | undefined = noReproducible ? false : reproducible;
  const macroOpts = macroOptsFromFlags({ allowMacros, stripMacros });
  const badFolder = allowedDirError('batch', [allowedDirRaw]);
  if (badFolder !== undefined) return usage(out, badFolder);
  // Jail for image `filePath` inserts: explicit --allowed-dir wins, else the
  // input document's own directory (never bare process.cwd()). A document whose
  // folder is missing is reported when it is read; batches without `filePath`
  // ops pass the folder through inertly.
  let batchAllowedDir: string | undefined = allowedDirRaw ?? path.dirname(path.resolve(file as string));
  try {
    batchAllowedDir = await fsp.realpath(batchAllowedDir);
  } catch {
    /* the lexical form stays */
  }
  // A broken astra.json is reported by the handler of run.ts, before anything is read or written.
  const project = projectDefaults();
  author = project.take('author', author);
  if (verb === undefined) styleGuideRaw = project.take('styleGuide', styleGuideRaw);
  project.note();
  // Guide attach (fail-closed before any read/apply): unknown names, jail
  // escapes, and remote URLs refuse with E_VALIDATION/E_SANDBOX and write
  // nothing. File refs jail to --allowed-dir when one is in play, else the
  // input document folder. One guide per invocation; --stream applies it to
  // the whole stream.
  let styleGuide: StyleGuideConfig | undefined;
  let styleGuideWarnings: string[] = [];
  if (styleGuideRaw !== undefined) {
    try {
      const resolved = resolveNamedGuide(styleGuideRaw, allowedDirRaw);
      styleGuide = resolved.config;
      styleGuideWarnings = [...resolved.warnings];
      for (const w of resolved.warnings) printStderr(`${CLI_NAME}: WARNING: ${w}`);
    } catch (err: unknown) {
      const rawMsg = err instanceof Error ? err.message : String(err);
      return failWithCode(out, rawMsg, inferBatchCode(err, 'E_VALIDATION'), undefined, undefined, err);
    }
  }
  if (matrixRaw !== undefined && outPath === undefined) {
    return usage(out, 'batch --matrix requires --out <path template with {{column}}> (one row = one --out; in-place writes are refused for matrix runs)');
  }
  const flagCeilings: ZipCeilingOverrides = {};
  try {
    if (maxRatioRaw !== undefined) flagCeilings.maxRatio = parseMaxRatioFlag(maxRatioRaw);
    if (maxBytesRaw !== undefined) flagCeilings.maxUncompressedBytes = parseMaxUncompressedBytesFlag(maxBytesRaw);
  } catch (err: unknown) {
    return usage(out, err instanceof Error ? err.message : String(err));
  }
  if (!stream && onErrorRaw !== undefined) {
    return usage(out, 'batch --on-error requires --stream (stream-only line-failure policy, e.g. `astra batch <docx> - --stream --on-error=continue`)');
  }
  if (!stream && maxErrorsRaw !== undefined) {
    return usage(out, 'batch --max-errors requires --stream (stream-only circuit breaker, e.g. `astra batch <docx> - --stream --max-errors=10`)');
  }
  if (stream) {
    return await withReproducibleEnv(effectiveReproducible, () => withAuthorEnv(author, () =>
      cmdBatchStream(out, {
        file,
        opsPath,
        outPath,
        sequential,
        skipValidate,
        strict,
        noHistory,
        flagCeilings,
        dryRun,
        backupGiven,
        backupRaw,
        matrixRaw,
        targetTextRaw,
        appendRaw,
        onErrorRaw,
        maxErrorsRaw,
        force,
        reproducible: effectiveReproducible,
        macroOpts,
        allowedDir: batchAllowedDir,
        styleGuide,
        styleGuideWarnings,
      })
    ));
  }

  let docx: Buffer;
  let opsFile: OpsFile;
  if (shortcut) {
    // Shortcut acquisition: no ops file. --append synthesizes an
    // anchor:end paragraph insert (no id needed); --target-text resolves via
    // the existing engine search to one node id and synthesizes a replace.
    // Everything below (extensions, schema gate, rollback, validation,
    // exit codes) is the shared ops-file path unchanged.
    try {
      docx = await readDocx(file);
    } catch (err: unknown) {
      const read = classifyFileReadError(err, file);
      if (read !== undefined) return failWithCode(out, read.message, read.code, undefined, read.remedy, err);
      const rawMsg = err instanceof Error ? err.message : String(err);
      const code = /ENOENT|no such file/i.test(rawMsg) ? 'E_IO' : inferBatchCode(err, 'E_VALIDATION');
      return failWithCode(
        out,
        rawMsg,
        code,
        undefined,
        'check the file paths exist and are readable, then retry',
        err
      );
    }
    const appendText = appendRaw as string;
    if (verb !== undefined) {
      try {
        const reader = await withZipCeilingEnv(flagCeilings, () => new DocxParser(docx, macroOpts));
        const readerAst = await withGatedEngineOutput(out, () => reader.getAST());
        const built = verb.build(reader, readerAst);
        if (typeof built === 'number') return built;
        opsFile = built;
      } catch (err: unknown) {
        return failWithCode(out, err instanceof Error ? err.message : String(err), inferBatchCode(err, 'E_VALIDATION'), undefined, undefined, err);
      }
    } else if (targetTextRaw !== undefined) {
      const needle = targetTextRaw;
      let hits: Array<{ id: string }>;
      try {
        // Same parser + ceilings + gating as the batch load below; this AST
        // is resolution-only (search never mutates) and discarded — the
        // shared path re-parses for the apply.
        const resolver = await withZipCeilingEnv(flagCeilings, () => new DocxParser(docx, macroOpts));
        const resolverAst = await withGatedEngineOutput(out, () => resolver.getAST());
        hits = resolver.searchNodesInAST(resolverAst, needle);
      } catch (err: unknown) {
        return failWithCode(
          out,
          err instanceof Error ? err.message : String(err),
          inferBatchCode(err, 'E_VALIDATION'),
          undefined,
          undefined,
          err
        );
      }
      if (hits.length === 0) {
        return failWithCode(
          out,
          `E_VALIDATION: batch --target-text ${JSON.stringify(needle)} matched 0 nodes, nothing written.`,
          'E_VALIDATION',
          undefined,
          'run `astra search <docx> <text>` to list matches, then retry with text matching exactly one node (or use explicit node ids via `astra inspect` + an ops file)',
          `target-text matched 0 nodes for ${needle}`
        );
      }
      if (hits.length > 1 || hits[0] === undefined) {
        const ids = hits.slice(0, 3).map((h) => h.id).join(',');
        return failWithCode(
          out,
          `E_VALIDATION: batch --target-text ${JSON.stringify(needle)} matched ${hits.length} node${hits.length === 1 ? '' : 's'} (${ids}${hits.length > 3 ? ',...' : ''}), refusing to guess which to edit, nothing written.`,
          'E_VALIDATION',
          undefined,
          'refine --target-text to match exactly one node (see `astra search <docx> <text>`), or use explicit node ids via `astra inspect` + an ops file',
          `target-text matched ${hits.length} nodes for ${needle}`
        );
      }
      opsFile = { operations: [{ action: 'replace', target: hits[0].id, text: appendText }] };
    } else {
      opsFile = {
        operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: appendText }],
      };
    }
  } else {
    // A mail merge needs no operations: the values go into the `{{column}}` places of the document.
    if (opsPath === undefined && matrixRaw === undefined) return usage(out, 'batch requires <docx> <ops.json>');
    const opsArg = opsPath;
    let opsRaw: string;
    // R-44: ops path `-` reads ops JSON from stdin (same parseOpsFile path,
    // same errors/exit codes as a file). TTY + empty guards return usage
    // errors (exit 2) so a missing pipe fails fast instead of hanging.
    if (opsArg === '-' && process.stdin.isTTY) {
      return usage(
        out,
        'E_VALIDATION: batch ops path "-" reads ops JSON from stdin, but stdin is a terminal (nothing piped). Remedy: pipe ops JSON, e.g. `cat ops.json | astra batch <docx> -`, or pass an ops file path.'
      );
    }
    try {
      if (opsArg === '-') {
        const [docBuf, stdinRaw] = await Promise.all([readDocx(file), readStdinText()]);
        if (stdinRaw.trim() === '') {
          return usage(
            out,
            'E_VALIDATION: batch ops path "-" read empty stdin. Remedy: pipe a bare operations array or { "operations": [ ... ] } as JSON, e.g. `cat ops.json | astra batch <docx> -`.'
          );
        }
        docx = docBuf;
        opsRaw = stdinRaw;
      } else {
        [docx, opsRaw] = await Promise.all([readDocx(file), opsArg === undefined ? Promise.resolve('[]') : fsp.readFile(opsArg, 'utf8')]);
      }
    } catch (err: unknown) {
      // F5-CLI: IO failures also carry a machine code (human + --json).
      // Missing files are E_IO; engine-thrown codes pass through unchanged.
      // Read failures (missing/corrupt/directory, docx or ops side) use the
      // single normalized shape; anything else keeps the existing path.
      const rawMsg = err instanceof Error ? err.message : String(err);
      const namesOps = opsArg !== undefined && opsArg !== '-' && rawMsg.includes(opsArg);
      const read = classifyFileReadError(err, namesOps ? opsArg : file);
      if (read !== undefined) return failWithCode(out, read.message, read.code, undefined, read.remedy, err);
      const code = /ENOENT|no such file/i.test(rawMsg) ? 'E_IO' : inferBatchCode(err, 'E_VALIDATION');
      return failWithCode(
        out,
        rawMsg,
        code,
        undefined,
        'check the file paths exist and are readable, then retry',
        err
      );
    }
    try {
      opsFile = parseOpsFile(opsRaw);
    } catch (err: unknown) {
      return failWithCode(
        out,
        err instanceof Error ? err.message : String(err),
        inferBatchCode(err, 'E_VALIDATION'),
        undefined,
        undefined,
        err
      );
    }
  }
  // Build jobs: a plain run is one job; --matrix fans out to one job per
  // CSV data row (ops strings + --out substituted literally per row, each
  // row starting from the pristine input). All row outputs resolve before
  // any write so a duplicate/guessing collision fails closed with nothing
  // written. A row failure stops the run (earlier row outputs stay — each
  // row is atomic, the matrix as a whole is not).
  let jobs: BatchJob[];
  if (matrixRaw !== undefined) {
    const csvSource = matrixRaw;
    let csvRaw: string;
    try {
      csvRaw = await fsp.readFile(csvSource, 'utf8');
    } catch (err: unknown) {
      const read = classifyFileReadError(err, csvSource);
      if (read !== undefined) return failWithCode(out, read.message, read.code, undefined, 'check the vars.csv path exists and is readable, then retry', err);
      const rawMsg = err instanceof Error ? err.message : String(err);
      return failWithCode(out, rawMsg, 'E_IO', undefined, 'check the vars.csv path exists and is readable, then retry', err);
    }
    let headers: string[];
    let rows: Array<Record<string, string>>;
    try {
      ({ headers, rows } = parseMatrixCsv(csvRaw, csvSource));
    } catch (err: unknown) {
      return failWithCode(out, err instanceof Error ? err.message : String(err), 'E_VALIDATION', undefined, undefined, err);
    }
    // A name the document asks for and the file does not have is a typing mistake that would go out in every copy.
    let asked: string[];
    try {
      asked = documentPlaceholderNames(docx);
    } catch (err: unknown) {
      return failWithCode(out, err instanceof Error ? err.message : String(err), inferBatchCode(err, 'E_VALIDATION'), undefined, undefined, err);
    }
    const lacking = asked.filter((name) => !headers.includes(name));
    if (lacking.length > 0) {
      return failWithCode(
        out,
        `E_VALIDATION: the document asks for ${lacking.map((name) => `{{${name}}}`).join(', ')}, and "${path.basename(csvSource)}" has no column of that name. Nothing was written.`,
        'E_VALIDATION',
        undefined,
        `add the column, or write one of these names in the document: ${headers.join(', ')}; text styled as code is left as written`
      );
    }
    if (asked.length === 0 && opsFile.operations.length === 0) {
      return usage(out, 'batch --matrix: the document holds no {{column}} and there are no operations, so every copy would be the input');
    }
    const outTemplate = outPath as string;
    const seenOuts = new Set<string>();
    const fileNameNotes: string[] = [];
    let template: Buffer | undefined;
    jobs = [];
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r] as Record<string, string>;
      const ctx = `matrix row ${r + 1}`;
      let rowOut: string;
      let rowOps: unknown;
      try {
        const named = rowForFileName(row, outTemplate, ctx);
        fileNameNotes.push(...named.notes);
        rowOut = substituteMatrixString(outTemplate, named.row, `--out ${ctx}`);
        rowOps = substituteMatrixVars(opsFile.operations, row, ctx);
      } catch (err: unknown) {
        return failWithCode(out, err instanceof Error ? err.message : String(err), 'E_VALIDATION', undefined, undefined, err);
      }
      if (rowOut.trim() === '') {
        return failWithCode(
          out,
          `E_VALIDATION: ${ctx} produced an empty --out path.`,
          'E_VALIDATION',
          undefined,
          'give --out a template with literal {{column}} placeholders that resolve to a non-empty path per row',
          ctx
        );
      }
      const absOut = path.resolve(rowOut);
      if (seenOuts.has(absOut)) {
        return failWithCode(
          out,
          `E_VALIDATION: ${ctx} resolves to the same --out as an earlier row ("${rowOut}").`,
          'E_VALIDATION',
          undefined,
          'make the --out template unique per row (e.g. include a {{column}} that differs per row)',
          rowOut
        );
      }
      seenOuts.add(absOut);
      let rowDocx: Buffer;
      try {
        if (asked.length > 0 && template === undefined) {
          // A file without paragraph ids gets them from its text: give them now, so ids taken from the template still name it.
          template = await withZipCeilingEnv(flagCeilings, () => new DocxParser(docx, macroOpts).rezipWithIds({ reproducible: true }));
        }
        rowDocx = asked.length > 0 ? fillDataPlaceholders(template!, row) : docx;
      } catch (err: unknown) {
        return failWithCode(out, err instanceof Error ? err.message : String(err), inferBatchCode(err, 'E_VALIDATION'), undefined, undefined, err);
      }
      jobs.push({ opsFile: { ...opsFile, operations: rowOps as unknown[] }, docx: rowDocx, target: rowOut, rowLabel: ctx });
    }
    for (const note of fileNameNotes) print(out, note);
  } else {
    jobs = [{ opsFile, target: (outPath ?? file) as string, rowLabel: undefined }];
  }
  // An explicit --out target that exists refuses without --force (create/
  // import parity); in-place writes and dry runs never gate. Matrix row
  // targets all resolve before any write so a collision fails closed first.
  if (!dryRun && !force && outPath !== undefined) {
    for (const job of jobs) {
      try {
        await fsp.access(job.target);
      } catch {
        continue;
      }
      return usage(out, `batch: --out target "${path.basename(job.target)}" already exists (refusing to overwrite without --force)`);
    }
  }
  if (stripMacros && !dryRun) {
    for (const job of jobs) {
      const nameRefusal = macroStripNameRefusal(
        'batch',
        job.target,
        'write the result to a .docx with --out <name>.docx, or use --allow-macros to keep the macro parts in the .docm',
      );
      if (nameRefusal !== null) return usage(out, nameRefusal);
    }
  }
  const backupState: BackupState = {
    path: backupGiven && !dryRun ? resolveBackupPath(file, backupRaw) : undefined,
    done: false,
  };
  if (backupGiven && dryRun) {
    printStderr(`${CLI_NAME}: note: --backup skipped: --dry-run writes nothing`);
  }
  for (const job of jobs) {
    const code = await withReproducibleEnv(effectiveReproducible, () => withAuthorEnv(author, () => runBatchJob(out, {
      file,
      docx: job.docx ?? docx,
      original: docx,
      filled: job.docx !== undefined && job.docx !== docx,
      opsFile: job.opsFile,
      ...(verb !== undefined ? { label: verb.name.toUpperCase() } : {}),
      target: job.target,
      sequential,
      skipValidate,
      strict,
      noHistory,
      flagCeilings,
      dryRun,
      backupState,
      rowLabel: job.rowLabel,
      reproducible: effectiveReproducible,
      macroOpts,
      allowedDir: batchAllowedDir,
      styleGuide,
      styleGuideWarnings,
    })));
    if (code !== EXIT_OK) return code;
  }
  if (matrixRaw !== undefined) {
    print(out, `MATRIX OK ${file} (rows=${jobs.length}${dryRun ? ', dry run, writes nothing' : ''})`);
    for (const job of jobs) print(out, `  ${job.target}`);
    printJson(out, { ok: true, matrix: true, file, rows: jobs.map((j) => j.target), dryRun });
  }
  return EXIT_OK;
}

/** History message of a batch: the number of operations and up to five distinct action names in order of first use. */
function batchRevisionMessage(applied: number, ops: readonly unknown[]): string {
  const names: string[] = [];
  for (const op of ops) {
    const action = (op as { action?: unknown } | null)?.action;
    if (typeof action === 'string' && !names.includes(action) && names.length < 5) names.push(action);
  }
  return `batch: ${applied} operation(s)${names.length > 0 ? ` (${names.join(', ')})` : ''}`;
}

export async function runBatchJob(out: GlobalOpts, ctx: RunBatchJobCtx): Promise<number> {
  const file = ctx.file;
  const docx = ctx.docx;
  const opsFile = ctx.opsFile;
  const target = ctx.target;
  const sequential = ctx.sequential;
  const skipValidate = ctx.skipValidate;
  // Set when the gate let errors the file already had pass; reported with the result.
  let tolerated: ToleratedVerdict | undefined;
  const flagCeilings = ctx.flagCeilings;
  const rowSuffix = ctx.rowLabel !== undefined ? ` [${ctx.rowLabel}]` : '';
  // CLI-level op extensions (heading/clearDoc) expand before the engine gate.
  let engineOps: unknown[];
  let clearCount = 0;
  try {
    ({ ops: engineOps, clearCount } = expandCliOps(opsFile.operations));
  } catch (err: unknown) {
    return failWithCode(
      out,
      err instanceof Error ? err.message : String(err),
      inferBatchCode(err, 'E_VALIDATION'),
      undefined,
      undefined,
      err
    );
  }
  // Clear-only batches (only `{action:'clearDoc'}` ops) skip the engine
  // schema gate (its min(1) would reject the now-empty op list); the reset
  // itself is applied + validated below.
  const clearOnly = engineOps.length === 0 && (clearCount > 0 || ctx.filled === true);
  const checked = clearOnly
    ? null
    : BatchOperationsSchema.safeParse({
        operations: engineOps,
        ...(opsFile.sequential !== undefined ? { sequential: opsFile.sequential } : {}),
        ...(opsFile.maxRatio !== undefined ? { maxRatio: opsFile.maxRatio } : {}),
        ...(opsFile.maxUncompressedBytes !== undefined ? { maxUncompressedBytes: opsFile.maxUncompressedBytes } : {}),
        ...(sequential !== undefined ? { sequential } : {}),
      });
  if (checked !== null && !checked.success) {
    const detail = checked.error.issues
      .slice(0, 3)
      .map((iss) => `${iss.path.join('.') || '(root)'}: ${iss.message}`)
      .join('; ');
    // F5-CLI: cap violations (too_big on operations) are E_QUOTA,
    // shape violations are E_VALIDATION — both in human + --json.
    // Array-level overflow only (path length 1): a field-length violation
    // (e.g. operations.0.match too long) is E_VALIDATION, never quota.
    const isQuota = checked.error.issues.some(
      (iss) =>
        iss.code === 'too_big' &&
        iss.path.length === 1 &&
        String(iss.path[0] ?? '') === 'operations'
    );
    const code: 'E_VALIDATION' | 'E_QUOTA' = isQuota ? 'E_QUOTA' : 'E_VALIDATION';
    const remedy =
      code === 'E_QUOTA'
        ? 'split into batches of <= 500 operations (sequential:true) and retry'
        : chartTypeSchemaRemedy(detail) ??
          chartHoleSizeSchemaRemedy(detail) ??
          operationIssueRemedy(engineOps, checked.error.issues, { pointer: BATCH_SCHEMA_POINTER }) ??
          'single edit = 1-item batch with canonical shapes';
    return failWithCode(out, `invalid operations: ${detail}.`, code, { issues: detail }, remedy, checked.error);
  }
  // R-8: effective ceilings — explicit CLI flags win over ops-file values,
  // either wins over env/default (env applies inside the DocxParser gate).
  const fileCeilings: ZipCeilingOverrides =
    checked !== null
      ? {
          ...(checked.data.maxRatio !== undefined ? { maxRatio: checked.data.maxRatio } : {}),
          ...(checked.data.maxUncompressedBytes !== undefined
            ? { maxUncompressedBytes: checked.data.maxUncompressedBytes }
            : {}),
        }
      : {};
  const ceilings: ZipCeilingOverrides = {
    ...(fileCeilings.maxRatio !== undefined ? { maxRatio: fileCeilings.maxRatio } : {}),
    ...(fileCeilings.maxUncompressedBytes !== undefined
      ? { maxUncompressedBytes: fileCeilings.maxUncompressedBytes }
      : {}),
    ...(flagCeilings.maxRatio !== undefined ? { maxRatio: flagCeilings.maxRatio } : {}),
    ...(flagCeilings.maxUncompressedBytes !== undefined
      ? { maxUncompressedBytes: flagCeilings.maxUncompressedBytes }
      : {}),
  };
  try {
    let working = docx;
    if (clearCount > 0) {
      try {
        working = clearDocumentBody(working);
      } catch (err: unknown) {
        return failWithCode(
          out,
          err instanceof Error ? err.message : String(err),
          'E_VALIDATION',
          undefined,
          'pick a valid .docx and retry',
          err
        );
      }
    }
    if (engineOps.length === 0) {
      // Clear-only batch: the body reset IS the batch. Gate + write.
      // R-8: flag/file ceilings scope the DocxParser zip-bomb gate.
      const cleared = await withZipCeilingEnv(ceilings, () => new DocxParser(working, ctx.macroOpts));
      // Refused before the backup and the history record: a refusal writes nothing.
      if (!ctx.dryRun) {
        const nameRefusal = macroOutputRefusal('batch', target, cleared.getMacroParts(), ctx.macroOpts !== undefined && 'stripMacros' in ctx.macroOpts);
        if (nameRefusal !== null) return usage(out, nameRefusal);
      }
      if (!skipValidate) {
        const validation = await withGatedEngineOutput(out, () => cleared.validateOOXML({ maxErrors: BASELINE_MAX_ERRORS, officeVersion: out.officeVersion }));
        const verdict = await judgeGate(validation, ctx.strict, () => docx, out.officeVersion);
        if (verdict.kind === 'tolerated') tolerated = verdict;
        if (refuses(verdict)) {
          return failWithCode(
            out,
            verdict.kind === 'introduced'
              ? `${clearCount > 0 ? 'clearDoc' : 'the data'} applied but ${introducedText(verdict, String((validation.errors[0] as { description?: unknown } | undefined)?.description ?? 'OOXML invalid').slice(0, 500))}`
              : `${clearCount > 0 ? 'clearDoc' : 'the data'} applied but post-batch validation failed, nothing written.`,
            'E_VALIDATION',
            undefined,
            'pick a valid .docx and retry',
            JSON.stringify(validation.errors ?? 'post-batch validation failed')
          );
        }
      }
      if (ctx.dryRun) {
        const beforeParser = await withZipCeilingEnv(ceilings, () => new DocxParser(docx, ctx.macroOpts));
        const beforeAst = await withGatedEngineOutput(out, () => beforeParser.getAST());
        const preview: DryRunPreview[] = [];
        for (const sec of beforeAst.sections ?? []) {
          for (const n of sec.nodes ?? []) {
            preview.push({ nodeId: n.id, before: n.metadata?.text ?? '', after: null });
          }
        }
        if (clearCount > 0) preview.push({ nodeId: '(empty paragraph)', before: null, after: '' });
        else preview.length = 0;
        reportDryRun(out, { file, target, appliedCount: 0, cleared: clearCount, preview, normalized: previewNormalizedForDisplay(working, ctx.macroOpts), rowLabel: ctx.rowLabel });
        return EXIT_OK;
      }
      const clearBusy = await refuseWhenHistoryBusy(out, { file, target, noHistory: ctx.noHistory === true });
      if (clearBusy !== undefined) return clearBusy;
      const clearBackupCode = await ensureBackupCopy(out, file, ctx.original ?? docx, target, ctx.backupState);
      if (clearBackupCode !== undefined) return clearBackupCode;
      // Display-only: the gate above already rezipped through the core
      // (healing + logging); capture that log before the save rezip below
      // replaces it, then merge both so every rewrite is reported once.
      const clearGateNormalized = skipValidate ? [] : readParserNormalizations(cleared);
      const clearBytes = cleared.rezip({ reproducible: ctx.reproducible });
      const clearNormalized = mergeNormalized(clearGateNormalized, readParserNormalizations(cleared));
      await writeDocx(target, clearBytes);
      const clearHistory = await recordBatchRevision({ file, target, parser: cleared, message: clearCount > 0 ? 'batch: clear document' : 'batch: fill from data', noHistory: ctx.noHistory === true });
      print(out, `${ctx.label ?? 'BATCH'} OK ${file} -> ${target} (applied=${clearCount} cleared=${clearCount} ${formatNormalizedInline(clearNormalized)})${rowSuffix}`);
      if (tolerated) printStderr(`${CLI_NAME}: NOTE: ${toleratedNote(tolerated)}`);
      printJson(out, {
        ok: true,
        file,
        output: target,
        appliedCount: clearCount,
        cleared: clearCount,
        skippedIds: [],
        normalized: clearNormalized,
        ...toleratedFields(tolerated),
        ...(clearHistory ? { history: clearHistory } : {}),
        ...(ctx.rowLabel !== undefined ? { row: ctx.rowLabel } : {}),
        ...(ctx.backupState.path !== undefined ? { backup: ctx.backupState.path } : {}),
        ...(ctx.reproducible ? { reproducible: true } : {}),
      });
      return EXIT_OK;
    }
    // R-8: flag/file ceilings scope the DocxParser zip-bomb gate for this load.
    const parser = await withZipCeilingEnv(ceilings, () => new DocxParser(working, ctx.macroOpts));
    if (!ctx.dryRun) {
      const nameRefusal = macroOutputRefusal('batch', target, parser.getMacroParts(), ctx.macroOpts !== undefined && 'stripMacros' in ctx.macroOpts);
      if (nameRefusal !== null) return usage(out, nameRefusal);
    }
    // A document with repeated paragraph ids is repaired when it is saved. When the result goes into the
    // input file and a history repository exists, the state before is recorded so one revert returns it.
    const dupPreState =
      ctx.noHistory !== true &&
      getDuplicateParaIdPolicy() === 'renumber' &&
      path.resolve(target) === path.resolve(file) &&
      hasHistorySidecar(file) &&
      parser.getDuplicateParaIds().length > 0
        ? { xml: parser.readDocumentXml(), extras: extrasRecord(trackedExtras(parser.capturePackageSnapshot())) }
        : null;
    const ast = await withGatedEngineOutput(out, () => parser.getAST());
    const engine = new OperationEngine(ast, parser, ctx.styleGuide !== undefined ? { styleGuide: ctx.styleGuide } : undefined);
    if (checked === null) {
      // Unreachable: clear-only batches return above (their op list is empty).
      return failWithCode(
        out,
        'E_VALIDATION: no operations to apply.',
        'E_VALIDATION',
        undefined,
        'pass a non-empty operations array; see `astra batch --schema`',
        'E_VALIDATION: no operations to apply.'
      );
    }
    const batchInput = checked.data;
    const idsBefore = new Set(collectAstIdTexts(ast).order);
    const res = await withGatedEngineOutput(out, () =>
      engine.executeBatch({
        // Strict schema already gated the payload; engine re-validates deep values.
        operations: batchInput.operations as unknown as Parameters<OperationEngine['executeBatch']>[0]['operations'],
        sequential: batchInput.sequential,
        dryRun: ctx.dryRun,
        ...(ctx.allowedDir !== undefined ? { allowedDir: ctx.allowedDir } : {}),
      })
    );
    if (!res.success) {
      const first = res.errors[0];
      // Flatten + clean the engine payload BEFORE composing: errors[0].error
      // is a multi-line stack, so composing first and cleaning after would cut
      // the self-correction hint off at the first stack frame. Clean parts,
      // then join into the single human line.
      const flatErr = String(first?.error ?? 'unknown').replace(/\s+/g, ' ').slice(0, 500);
      const cleanErrPart = rewriteMcpRemedies(cleanCliMessage(flatErr));
      const rawHint = first && 'hint' in first && typeof first.hint === 'string' ? first.hint : '';
      const cleanHintPart = rawHint ? rewriteMcpRemedies(cleanCliMessage(rawHint)).replace(/[.]+$/, '') : '';
      // F5-CLI: surface the backend machine code (E_QUOTA for caps, else E_VALIDATION).
      const code = inferBatchCode(first?.error ?? flatErr, 'E_VALIDATION');
      // Prefer the engine's own remedy when it carried one (authored refusal
      // text rides on the failure entry; jail + allowed-dir remedies ride in
      // the message); the generic re-inspect text stays the fallback.
      const specificRemedy = engineRemedyValue(first?.remedy) ?? engineRemedyOneLine(first?.error);
      // Hygiene: engine error payloads carry full stacks — the --json envelope
      // gets the same cleaned one-liners as the human output (never frames).
      const cleanErrors = res.errors.slice(0, 3).map((e) => ({
        operationIndex: (e as { operationIndex?: unknown }).operationIndex,
        // The same two fields as the reply itself: what failed, and what to do.
        ...splitRemedy(rewriteMcpRemedies(cleanCliMessage(String((e as { error?: unknown }).error ?? 'unknown')))),
        hint:
          'hint' in (e as Record<string, unknown>) && typeof (e as { hint?: unknown }).hint === 'string'
            ? rewriteMcpRemedies(cleanCliMessage(String((e as { hint?: unknown }).hint)))
            : undefined,
      }));
      return failWithCode(
        out,
        cleanHintPart
          ? `batch failed (rollback=${res.rollbackTriggered}): ${cleanErrPart}. Hint: ${cleanHintPart}`
          : `batch failed (rollback=${res.rollbackTriggered}): ${cleanErrPart}.`,
        code,
        { rollbackTriggered: res.rollbackTriggered, errors: cleanErrors },
        specificRemedy ??
          're-inspect ids via `astra inspect` (or `astra search <docx> <text>` to locate text, `anchor:end` to append) and retry sequentially. Nothing was written',
        String(first?.error ?? flatErr)
      );
    }
    if (ctx.dryRun) {
      // Preview mode: the engine already applied, validated cheaply, and
      // rewound. Run the same full post-batch gate over the would-be bytes
      // so a dry-run OK stays honest, then report and write nothing.
      if (!skipValidate && res.dryRunBytes) {
        let postParser: DocxParser;
        try {
          postParser = new DocxParser(res.dryRunBytes, ctx.macroOpts);
        } catch (err: unknown) {
          return failWithCode(
            out,
            'dry run applied but the result package is unreadable, nothing written.',
            'E_VALIDATION',
            undefined,
            'pick a valid .docx and retry',
            err
          );
        }
        const validation = await withGatedEngineOutput(out, () => postParser.validateOOXML({ maxErrors: BASELINE_MAX_ERRORS, officeVersion: out.officeVersion }));
        const dryVerdict = await judgeGate(validation, ctx.strict, () => docx, out.officeVersion);
        if (refuses(dryVerdict)) {
          const firstGate = validation.errors[0] as
            | { description?: unknown; message?: unknown; xpath?: unknown; xPath?: unknown; path?: unknown }
            | undefined;
          const firstGateDesc =
            (typeof firstGate?.description === 'string' && firstGate.description) ||
            (typeof firstGate?.message === 'string' && firstGate.message) ||
            (firstGate ? JSON.stringify(firstGate) : 'OOXML invalid');
          return failWithCode(
            out,
            dryVerdict.kind === 'introduced'
              ? `dry run: batch would apply but ${introducedText(dryVerdict, String(firstGateDesc).slice(0, 500))}`
              : `dry run: batch would apply but post-batch validation fails, nothing written: ${String(firstGateDesc).slice(0, 500)}.`,
            'E_VALIDATION',
            undefined,
            remedyForPostBatchValidation(firstGate?.xPath ?? firstGate?.xpath ?? firstGate?.path, firstGateDesc),
            JSON.stringify(validation.errors.slice(0, 3))
          );
        }
      }
      reportDryRun(out, {
        file,
        target,
        appliedCount: res.appliedCount,
        cleared: clearCount,
        preview: res.preview ?? [],
        // Would-be rewrites: the engine dry-run captured its bytes through
        // the core rezip (which logged the normalizer pass) before rewinding,
        // so the live parser log is exactly what a real save would report.
        normalized: readParserNormalizations(parser),
        rowLabel: ctx.rowLabel,
        possiblyStaleBodyRefs: Array.isArray((res as { possiblyStaleBodyRefs?: unknown }).possiblyStaleBodyRefs)
          ? ((res as { possiblyStaleBodyRefs: unknown[] }).possiblyStaleBodyRefs.filter(
              (v): v is { nodeId: string; preview: string } =>
                typeof v === 'object' &&
                v !== null &&
                typeof (v as Record<string, unknown>)['nodeId'] === 'string' &&
                typeof (v as Record<string, unknown>)['preview'] === 'string'
            ) as { nodeId: string; preview: string }[])
          : [],
      });
      return EXIT_OK;
    }
    // Deletes of ids that are not there, and nothing else: the file is not written again and history gets no entry. Another output file is
    // a copy of it. Macros to strip are still to be taken out, and a copy of macro parts goes the usual way, which checks its name.
    const elsewhere = path.resolve(target) !== path.resolve(file);
    const macros = ctx.macroOpts !== undefined && 'stripMacros' in ctx.macroOpts ? true : elsewhere && parser.getMacroParts().length > 0;
    if (res.appliedCount === 0 && clearCount === 0 && res.skippedIds.length > 0 && !macros) {
      if (elsewhere) await writeDocx(target, docx);
      const warning = `nothing to delete: there is no ${res.skippedIds.join(', ')} in the document`;
      print(out, `${ctx.label ?? 'BATCH'} OK ${file} -> ${target} (applied=0 skipped=${res.skippedIds.length})${rowSuffix}`);
      printStderr(`${CLI_NAME}: NOTE: ${warning}`);
      printJson(out, { ok: true, file, output: target, appliedCount: 0, cleared: 0, skippedIds: res.skippedIds, normalized: [], warnings: [warning] });
      return EXIT_OK;
    }
    // A saved document never carries a template placeholder as its title: write it from the content.
    try {
      applyDocumentIdentity(ast, parser);
    } catch {
      /* the properties are advisory; a failure here must not block the write */
    }
    // One build for the request: the validator checks the bytes that are written.
    let checkedBytes: Buffer | undefined;
    if (!skipValidate) {
      const { bytes, validation } = await withGatedEngineOutput(out, () => parser.buildChecked({ maxErrors: BASELINE_MAX_ERRORS, officeVersion: out.officeVersion, reproducible: ctx.reproducible }));
      checkedBytes = bytes;
      const verdict = await judgeGate(validation, ctx.strict, () => docx, out.officeVersion);
      if (verdict.kind === 'tolerated') tolerated = verdict;
      if (refuses(verdict)) {
        const first = validation.errors[0] as
          | { description?: unknown; message?: unknown; xpath?: unknown; xPath?: unknown; path?: unknown }
          | undefined;
        const firstDesc =
          (typeof first?.description === 'string' && first.description) ||
          (typeof first?.message === 'string' && first.message) ||
          (first ? JSON.stringify(first) : 'OOXML invalid');
        return failWithCode(
          out,
          verdict.kind === 'introduced'
            ? `batch applied but ${introducedText(verdict, String(firstDesc).slice(0, 500))}`
            : `batch applied but post-batch validation failed, nothing written: ${String(firstDesc).slice(0, 500)}.`,
          'E_VALIDATION',
          undefined,
          remedyForPostBatchValidation(first?.xPath ?? first?.xpath ?? first?.path, firstDesc),
          JSON.stringify(validation.errors.slice(0, 3))
        );
      }
    }
    const skipped = res.skippedIds.length > 0 ? ` skipped=${res.skippedIds.length}` : '';
    const cleared = clearCount > 0 ? ` cleared=${clearCount}` : '';
    const batchWarnings: string[] = Array.isArray((res as { warnings?: unknown }).warnings)
      ? ((res as { warnings: unknown[] }).warnings.filter((v): v is string => typeof v === 'string'))
      : [];
    if (res.skippedIds.length > 0) batchWarnings.push(`nothing to delete: there is no ${res.skippedIds.join(', ')} in the document`);
    // A signed package, or one whose namespace prefixes were rewritten at open, says so in the batch output as well.
    const pkgNotes = packageNotes(parser.getPackageReport());
    if (pkgNotes) batchWarnings.unshift(...pkgNotes.warnings);
    const staleRefs: { nodeId: string; preview: string }[] = Array.isArray(
      (res as { possiblyStaleBodyRefs?: unknown }).possiblyStaleBodyRefs
    )
      ? ((res as { possiblyStaleBodyRefs: unknown[] }).possiblyStaleBodyRefs.filter(
          (v): v is { nodeId: string; preview: string } =>
            typeof v === 'object' &&
            v !== null &&
            typeof (v as Record<string, unknown>)['nodeId'] === 'string' &&
            typeof (v as Record<string, unknown>)['preview'] === 'string'
        ) as { nodeId: string; preview: string }[])
      : [];
    const cleanup = res as { prunedParts?: string[]; cleanupSkipped?: string; existingDefects?: string[]; chartUpdates?: unknown[] };
    const prunedParts = Array.isArray(cleanup.prunedParts) ? cleanup.prunedParts : [];
    const busy = await refuseWhenHistoryBusy(out, { file, target, noHistory: ctx.noHistory === true });
    if (busy !== undefined) return busy;
    const backupCode = await ensureBackupCopy(out, file, ctx.original ?? docx, target, ctx.backupState);
    if (backupCode !== undefined) return backupCode;
    // Without validation nothing is built yet. A tolerated guard refusal has no bytes either, and this build raises it.
    const finalBytes = checkedBytes ?? parser.rezip({ reproducible: ctx.reproducible });
    const batchNormalized = mergeNormalized(readEngineNormalized(res), readParserNormalizations(parser));
    if (dupPreState && batchNormalized.some((l) => l.startsWith('Renumbered duplicate'))) {
      await commitStateIfDiffersFromHead(file, dupPreState.xml, 'batch: state before duplicate paragraph ids were renumbered', dupPreState.extras);
    }
    if (!ctx.dryRun) {
      const nameRefusal = macroOutputRefusal('batch', target, parser.getMacroParts(), ctx.macroOpts !== undefined && 'stripMacros' in ctx.macroOpts);
      if (nameRefusal !== null) return usage(out, nameRefusal);
    }
    await writeDocx(target, finalBytes);
    // The ids of what the batch added, as `inspect` names them in the file just written.
    const sent = batchInput.operations as unknown as Array<Record<string, unknown>>;
    const known = new Set([...idsBefore, ...Object.values(res.renamedIds ?? {})]);
    const created = await withGatedEngineOutput(out, () => createdIdsAsSaved(known, ast, finalBytes, sent.map((op) => String(op['action'])), res.createdByOperation));
    const history = await recordBatchRevision({ file, target, parser, message: batchRevisionMessage(res.appliedCount, engineOps), noHistory: ctx.noHistory === true });
    print(out, `${ctx.label ?? 'BATCH'} OK ${file} -> ${target} (applied=${res.appliedCount}${cleared}${skipped} ${formatNormalizedInline(batchNormalized)})${rowSuffix}`);
    if (res.renamedIds) {
      for (const [from, to] of Object.entries(res.renamedIds)) print(out, `renamed ${from} -> ${to}`);
    }
    const resolution = revisionResolutionOf(res);
    if (resolution) print(out, `revisions: resolved=${resolution.resolved} unresolved=${resolution.stuck}`);
    for (const w of batchWarnings) {
      // The count that `replace` reports says what was done; it is not a warning.
      printStderr(`${CLI_NAME}: ${/^Replaced \d+ occurrences? of /.test(w) ? 'NOTE' : 'WARNING'}: ${w}`);
    }
    if (resolution && resolution.stuck > 0) printStderr(`${CLI_NAME}: WARNING: ${resolution.summary}`);
    const notTracked = (res as { notTracked?: { operationIndex: number; action: string; reason: string }[] }).notTracked ?? [];
    for (const item of notTracked) printStderr(`${CLI_NAME}: NOTE: operation ${item.operationIndex} (${item.action}) was applied without a tracked change: ${item.reason}.`);
    if (typeof cleanup.cleanupSkipped === 'string') printStderr(`${CLI_NAME}: NOTE: package cleanup skipped: ${cleanup.cleanupSkipped}`);
    for (const s of staleRefs) print(out, `possibly-stale ${s.nodeId}: "${truncLine(s.preview, 120)}"`);
    if (tolerated) printStderr(`${CLI_NAME}: NOTE: ${toleratedNote(tolerated)}`);
    const styleFindings = await styleReport(out, finalBytes, ctx.styleGuide, ctx.styleGuideWarnings, ctx.macroOpts);
    printJson(out, {
      ok: true,
      file,
      output: target,
      appliedCount: res.appliedCount,
      cleared: clearCount,
      skippedIds: res.skippedIds,
      ...(res.renamedIds ? { renamedIds: res.renamedIds } : {}),
      ...(created && created.createdNodeIds.length > 0 ? created : {}),
      normalized: batchNormalized,
      ...toleratedFields(tolerated),
      ...(history ? { history } : {}),
      ...(batchWarnings.length > 0 ? { warnings: batchWarnings } : {}),
      ...(resolution ? { revisionResolution: resolution.report, ...(resolution.remedy ? { revisionsRemedy: resolution.remedy } : {}) } : {}),
      ...(notTracked.length > 0 ? { notTracked } : {}),
      ...(pkgNotes ? { packageNotes: pkgNotes } : {}),
      ...(staleRefs.length > 0 ? { possiblyStaleBodyRefs: staleRefs } : {}),
      ...(Array.isArray(cleanup.chartUpdates) && cleanup.chartUpdates.length > 0 ? { chartUpdates: cleanup.chartUpdates } : {}),
      ...(prunedParts.length > 0 ? { prunedParts } : {}),
      ...(typeof cleanup.cleanupSkipped === 'string' ? { cleanupSkipped: cleanup.cleanupSkipped } : {}),
      ...(Array.isArray(cleanup.existingDefects) && cleanup.existingDefects.length > 0 ? { existingDefects: cleanup.existingDefects } : {}),
      ...(ctx.styleGuide !== undefined ? { styleGuide: summarizeStyleGuide(ctx.styleGuide) } : {}),
      ...(styleFindings.length > 0 ? { styleWarnings: styleFindings } : {}),
      ...(ctx.rowLabel !== undefined ? { row: ctx.rowLabel } : {}),
      ...(ctx.backupState.path !== undefined ? { backup: ctx.backupState.path } : {}),
      ...(ctx.reproducible ? { reproducible: true } : {}),
    });
    return EXIT_OK;
  } catch (err: unknown) {
    // F5-CLI: quota throws ([E_QUOTA] caps) + validation throws both land here —
    // preserve the code in human + --json instead of bare text.
    // R-8: E_LIMIT keeps its knob remedy (observed vs ceiling), not the id hint.
    // E_SANDBOX likewise keeps its engine remedy (e.g. the $ASTRA_TMPDIR
    // symlink/owner hint, which rides on the `.remedy` prop) — same preserve
    // pattern, never the re-inspect-ids text.
    // Unreadable-container throws (raw zip/buffer/dir text from the parser
    // load) take the single normalized shape instead of leaking raw text.
    const read = classifyFileReadError(err, file);
    if (read !== undefined) return failWithCode(out, read.message, read.code, undefined, read.remedy, err);
    const rawMsg = err instanceof Error ? err.message : String(err);
    const code = inferBatchCode(err, 'E_VALIDATION');
    const remedy =
      code === 'E_LIMIT'
        ? (extractEngineRemedy(rawMsg) ??
          'raise ASTRA_MAX_RATIO / --max-ratio or ASTRA_MAX_UNCOMPRESSED_BYTES / --max-uncompressed-bytes above the observed value, or use a smaller document')
        : code === 'E_SANDBOX'
          ? (extractEngineRemedy(rawMsg) ?? readErrRemedyProp(err) ?? getEngineRemedy('E_SANDBOX'))
          : code === 'E_CONFLICT' && readErrRemedyProp(err) !== undefined
            ? readErrRemedyProp(err)
            : rawMsg.includes('--allow-macros')
              ? undefined
              : 're-inspect ids via `astra inspect` (or `astra search <docx> <text>` to locate text, `anchor:end` to append) and retry. Nothing was written';
    return failWithCode(out, rawMsg, code, undefined, remedy, err);
  }
}

// ── Streaming batches over stdin (--stream) ───────────────────────────────
// One process, one resident parser + engine. Each non-blank stdin line is one
// batch routed through the same CLI gate (op extensions, schema, quotas) and
// the same engine executeBatch (per-op validation, cheap structural scan,
// integrity check, snapshot rollback) as a single batch call. The full
// validator runs only at save time (checkpoint / EOF), never per batch.
// stdout carries exactly one JSON object per processed line plus one closing
// summary; all prose goes to stderr. The single-batch path above is
// untouched: without --stream every byte behaves as before.

export type StreamOnError = 'abort' | 'continue';

export const STREAM_DEFAULT_ON_ERROR: StreamOnError = 'abort';
export const STREAM_DEFAULT_MAX_ERRORS = 10;

export interface StreamCmdArgs {
  file: string | undefined;
  opsPath: string | undefined;
  outPath: string | undefined;
  sequential: boolean | undefined;
  skipValidate: boolean;
  strict: boolean;
  noHistory: boolean;
  flagCeilings: ZipCeilingOverrides;
  dryRun: boolean;
  backupGiven: boolean;
  backupRaw: string | undefined;
  matrixRaw: string | undefined;
  targetTextRaw: string | undefined;
  appendRaw: string | undefined;
  onErrorRaw: string | undefined;
  maxErrorsRaw: string | undefined;
  force: boolean;
  reproducible: boolean | undefined;
  macroOpts: { allowMacros: true } | { stripMacros: true } | undefined;
  allowedDir?: string | undefined;
  /** Resolved --style-guide config (one guide for the invocation; streams apply it wholesale). */
  styleGuide?: StyleGuideConfig | undefined;
  /** Parser diagnostics of the resolved --style-guide (ride the stream eof summary). */
  styleGuideWarnings?: string[] | undefined;
}

export interface StreamSessionOpts {
  file: string;
  target: string;
  sequential: boolean | undefined;
  skipValidate: boolean;
  strict?: boolean;
  noHistory?: boolean;
  flagCeilings: ZipCeilingOverrides;
  backupState: BackupState;
  backupSource: Buffer;
  reproducible: boolean | undefined;
  macroOpts: { allowMacros: true } | { stripMacros: true } | undefined;
  onError: StreamOnError;
  maxErrors: number;
  allowedDir?: string | undefined;
  /** Resolved --style-guide config (one guide for the whole stream). */
  styleGuide?: StyleGuideConfig | undefined;
  /** Parser diagnostics of the resolved --style-guide (ride the stream eof summary). */
  styleGuideWarnings?: string[] | undefined;
}

interface StreamBatchFailure {
  code: string;
  message: string;
  remedy?: string;
  rollbackTriggered: boolean;
}

/** Split piped stdin into lines (handles split chunks and trailing \r). */
async function* readStdinLines(): AsyncGenerator<string> {
  let buf = '';
  const flushLine = (raw: string): string => (raw.endsWith('\r') ? raw.slice(0, -1) : raw);
  for await (const chunk of process.stdin as unknown as AsyncIterable<string | Buffer>) {
    buf += typeof chunk === 'string' ? chunk : chunk.toString('utf8');
    let idx = buf.indexOf('\n');
    while (idx >= 0) {
      yield flushLine(buf.slice(0, idx));
      buf = buf.slice(idx + 1);
      idx = buf.indexOf('\n');
    }
  }
  if (buf.length > 0) yield flushLine(buf);
}

/** Clean an engine batch failure into the trimmed ack fields (hints kept). */
function engineRemedyValue(source: unknown): string | undefined {
  // A failure entry's authored `.remedy` is already the remedy text (no
  // `Remedy:` label); tolerate a labelled value from older engine builds.
  if (typeof source !== 'string') return undefined;
  const flat = source.replace(/\s+/g, ' ');
  const idx = remedyAt(flat);
  const tail = idx >= 0 ? flat.slice(idx + 'Remedy:'.length) : flat;
  const clean = rewriteMcpRemedies(cleanCliMessage(tail)).replace(/^Remedy:\s*/i, '').replace(/[.]+$/, '').trim();
  return clean === '' ? undefined : clean;
}

function engineRemedyOneLine(source: unknown): string | undefined {
  // Backend-remedy preference: the failure's own `Remedy:` sentence when
  // present (e.g. jail + allowed-dir names on sandbox refusals), else
  // undefined for the generic re-inspect fallback. Single-line, stack-cut,
  // CLI path-hygienic (absolute paths neutralize to <path>, as everywhere).
  const flat = String(source ?? '').replace(/\s+/g, ' ');
  const idx = remedyAt(flat);
  if (idx < 0) return undefined;
  return engineRemedyValue(flat.slice(idx));
}

/** Clean an engine batch failure into the trimmed ack fields (hints kept). */
function describeStreamEngineFailure(res: {
  errors: Array<{ error?: unknown; hint?: unknown; remedy?: unknown; operationIndex?: unknown }>;
  rollbackTriggered: boolean;
}): StreamBatchFailure {
  const first = res.errors[0] as { error?: unknown; hint?: unknown; remedy?: unknown } | undefined;
  const flatErr = String(first?.error ?? 'unknown').replace(/\s+/g, ' ').slice(0, 500);
  const cleanErrPart = rewriteMcpRemedies(cleanCliMessage(flatErr));
  const rawHint = typeof first?.hint === 'string' ? (first.hint as string) : '';
  const cleanHintPart = rawHint ? rewriteMcpRemedies(cleanCliMessage(rawHint)).replace(/[.]+$/, '') : '';
  const code = inferBatchCode(first?.error ?? flatErr, 'E_VALIDATION');
  const message = cleanHintPart
    ? `batch failed (rollback=${res.rollbackTriggered}): ${cleanErrPart}. Hint: ${cleanHintPart}`
    : `batch failed (rollback=${res.rollbackTriggered}): ${cleanErrPart}.`;
  // Same engine-remedy preference as the single-batch path (authored refusal
  // text, then jail names, over the generic re-inspect fallback).
  const specificRemedy = engineRemedyValue(first?.remedy) ?? engineRemedyOneLine(first?.error);
  return {
    code,
    message,
    remedy:
      specificRemedy ??
      're-inspect ids via `astra inspect` (or `astra search <docx> <text>` to locate text, `anchor:end` to append) and retry sequentially. Nothing was written',
    rollbackTriggered: res.rollbackTriggered,
  };
}

/**
 * Flag/arg validation for --stream plus session wiring. Pre-session failures
 * use the standard fail path (nothing streamed yet, so no acks are owed).
 */
export async function cmdBatchStream(out: GlobalOpts, args: StreamCmdArgs): Promise<number> {
  const { file, opsPath } = args;
  if (!file) return usage(out, 'batch requires <docx> <ops.json>');
  if (opsPath !== '-') {
    return usage(
      out,
      'batch --stream requires ops path `-` (NDJSON batches on stdin, e.g. `cat batches.ndjson | astra batch <docx> - --stream`)'
    );
  }
  if (args.targetTextRaw !== undefined || args.appendRaw !== undefined) {
    return usage(out, 'batch --stream cannot be combined with --target-text/--append (one resident session, stdin batches only)');
  }
  if (args.matrixRaw !== undefined) {
    return usage(out, 'batch --stream cannot be combined with --matrix (stream lines are the fan-out)');
  }
  if (args.dryRun) {
    return usage(out, 'batch --stream cannot be combined with --dry-run (checkpoints write; use a single batch --dry-run for previews)');
  }
  let onError: StreamOnError = STREAM_DEFAULT_ON_ERROR;
  if (args.onErrorRaw !== undefined) {
    if (args.onErrorRaw !== 'abort' && args.onErrorRaw !== 'continue') {
      return usage(out, 'batch --on-error requires abort|continue (default abort)');
    }
    onError = args.onErrorRaw;
  }
  let maxErrors = STREAM_DEFAULT_MAX_ERRORS;
  if (args.maxErrorsRaw !== undefined) {
    if (!/^\d+$/.test(args.maxErrorsRaw) || !Number.isSafeInteger(Number(args.maxErrorsRaw))) {
      return usage(out, 'batch --max-errors requires a non-negative integer (default 10; 0 disables the breaker)');
    }
    maxErrors = Number(args.maxErrorsRaw);
  }
  const target = (args.outPath ?? file) as string;
  if (args.backupGiven) {
    const resolved = resolveBackupPath(file, args.backupRaw);
    const absBackup = path.resolve(resolved);
    if (absBackup === path.resolve(file) || absBackup === path.resolve(target)) {
      return usage(out, `batch --backup path "${resolved}" must differ from the input and the output (refusing to overwrite either)`);
    }
  }
  if (args.outPath !== undefined && !args.force) {
    try {
      await fsp.access(target);
      return usage(out, `batch: --out target "${path.basename(target)}" already exists (refusing to overwrite without --force)`);
    } catch {
      /* destination is free — proceed */
    }
  }
  if (args.macroOpts !== undefined && 'stripMacros' in args.macroOpts && !args.dryRun) {
    const nameRefusal = macroStripNameRefusal(
      'batch',
      target,
      'write the result to a .docx with --out <name>.docx, or use --allow-macros to keep the macro parts in the .docm',
    );
    if (nameRefusal !== null) return usage(out, nameRefusal);
  }
  if (process.stdin.isTTY) {
    return usage(
      out,
      'batch --stream reads NDJSON batches from stdin, but stdin is a terminal (nothing piped). Remedy: pipe batches, e.g. `cat batches.ndjson | astra batch <docx> - --stream`.'
    );
  }
  let docx: Buffer;
  try {
    docx = await readDocx(file);
  } catch (err: unknown) {
    const read = classifyFileReadError(err, file);
    if (read !== undefined) return failWithCode(out, read.message, read.code, undefined, read.remedy, err);
    const rawMsg = err instanceof Error ? err.message : String(err);
    const code = /ENOENT|no such file/i.test(rawMsg) ? 'E_IO' : inferBatchCode(err, 'E_VALIDATION');
    return failWithCode(out, rawMsg, code, undefined, 'check the file paths exist and are readable, then retry', err);
  }
  const sessionOpts: StreamSessionOpts = {
    file,
    target,
    sequential: args.sequential,
    skipValidate: args.skipValidate,
    strict: args.strict,
    noHistory: args.noHistory,
    flagCeilings: args.flagCeilings,
    backupState: {
      path: args.backupGiven ? resolveBackupPath(file, args.backupRaw) : undefined,
      done: false,
    },
    backupSource: docx,
    reproducible: args.reproducible,
    macroOpts: args.macroOpts,
    onError,
    maxErrors,
    allowedDir: args.allowedDir,
    styleGuide: args.styleGuide,
    styleGuideWarnings: args.styleGuideWarnings,
  };
  const emitLine = (ack: Record<string, unknown>): void => {
    console.log(JSON.stringify(ack));
  };
  let code: number;
  try {
    code = await withZipCeilingEnv(args.flagCeilings, () =>
      runStreamSession(out, docx, sessionOpts, readStdinLines(), emitLine)
    );
  } catch (err: unknown) {
    const rawMsg = err instanceof Error ? err.message : String(err);
    return failWithCode(out, rawMsg, inferBatchCode(err, 'E_VALIDATION'), undefined, undefined, err);
  } finally {
    // Early stops (abort / breaker) leave the pipe open; destroying stdin
    // lets the process exit instead of idling on an unread pipe.
    try {
      const stdin = process.stdin as unknown as { destroy?: () => void };
      if (typeof stdin.destroy === 'function') stdin.destroy();
    } catch {
      /* best-effort stdin teardown */
    }
  }
  return code;
}

/**
 * Resident stream session over an explicit line source. Emits exactly one ack
 * per non-blank line plus one closing summary, then returns the exit code.
 * Exported so tests can drive it with array lines (no stdin mocking).
 */
export async function runStreamSession(
  out: GlobalOpts,
  docx: Buffer,
  opts: StreamSessionOpts,
  lines: Iterable<string> | AsyncIterable<string>,
  emit: (ack: Record<string, unknown>) => void
): Promise<number> {
  const { file, target, skipValidate, flagCeilings, backupState, backupSource, reproducible, macroOpts, onError, maxErrors } = opts;
  let parser = await withZipCeilingEnv(flagCeilings, () => new DocxParser(docx, macroOpts));
  const openAst = await withGatedEngineOutput(out, () => parser.getAST());
  let engine = new OperationEngine(openAst, parser, opts.styleGuide !== undefined ? { styleGuide: opts.styleGuide } : undefined);
  let batchesApplied = 0;
  // Whether any line changed the document, and whether any line was only deletes of ids that are not there.
  let changedByLine = false;
  let batchesFailed = 0;
  let consecutiveFailures = 0;
  let revision = 0;
  // Bytes of the last successful write: the baseline for the next gate.
  let lastWritten: Buffer | undefined;
  let lineIndex = -1;
  const breakerArmed = maxErrors > 0;
  const breakerTripped = (): boolean => breakerArmed && consecutiveFailures >= maxErrors;

  const stderrLine = (code: string, text: string, remedy?: string): void => {
    // Each line's reply is on stdout; under --json that is the whole answer.
    if (out.json && !out.verbose) return;
    const cleanText = text.replace(/[.]+$/, '').trim() || text;
    printStderr(
      remedy !== undefined && remedy !== ''
        ? `${CLI_NAME}: error: [${code}] ${cleanText}. Remedy: ${remedy.replace(/[.]+$/, '')}`
        : `${CLI_NAME}: error: [${code}] ${cleanText}`
    );
  };

  /** Flush resident state to disk: full gate + backup-once + rezip + write. */
  const flushToDisk = async (): Promise<
    { ok: true } | { ok: false; code: KnownCliCode; message: string; remedy: string }
  > => {
    // Nothing changed since the last write: the file, its backup and its history stay as they were. Another output than the input is
    // still written once, because it was asked for, and so is the removal of macros.
    const stripping = opts.macroOpts !== undefined && 'stripMacros' in opts.macroOpts;
    if (!changedByLine && (lastWritten !== undefined || (!stripping && path.resolve(target) === path.resolve(file)))) return { ok: true };
    try {
      if (!skipValidate) {
        const validation = await withGatedEngineOutput(out, () => parser.validateOOXML({ maxErrors: BASELINE_MAX_ERRORS, officeVersion: out.officeVersion }));
        // The baseline is the file as it was last written (or the input before the first write).
        const verdict = await judgeGate(validation, opts.strict === true, () => lastWritten ?? backupSource, out.officeVersion);
        if (verdict.kind === 'tolerated') {
          printStderr(`${CLI_NAME}: NOTE: ${toleratedNote(verdict)}`);
        }
        if (refuses(verdict)) {
          const first = validation.errors[0] as
            | { description?: unknown; message?: unknown; xpath?: unknown; xPath?: unknown; path?: unknown }
            | undefined;
          const firstDesc =
            (typeof first?.description === 'string' && first.description) ||
            (typeof first?.message === 'string' && first.message) ||
            (first ? JSON.stringify(first) : 'OOXML invalid');
          return {
            ok: false,
            code: 'E_VALIDATION',
            message:
              verdict.kind === 'introduced'
                ? `stream save gated: ${introducedText(verdict, String(firstDesc).slice(0, 500))}`
                : `stream save gated: post-batch validation failed, nothing new written: ${String(firstDesc).slice(0, 500)}.`,
            remedy: remedyForPostBatchValidation(first?.xPath ?? first?.xpath ?? first?.path, firstDesc),
          };
        }
      }
      const isStripped = opts.macroOpts !== undefined && 'stripMacros' in opts.macroOpts;
      const nameRefusal = macroOutputRefusal('batch', target, parser.getMacroParts(), isStripped);
      if (nameRefusal !== null) {
        return {
          ok: false,
          code: 'E_VALIDATION',
          message: nameRefusal,
          remedy: `name the output "${path.basename(target)}" with a .docm extension, or add --strip-macros to remove the macro parts`,
        };
      }
      try {
        applyDocumentIdentity(await parser.getAST(), parser);
      } catch {
        /* the properties are advisory; a failure here must not block the write */
      }
      const finalBytes = parser.rezip({ reproducible });
      await assertBatchHistoryWritable({ file, target, noHistory: opts.noHistory === true });
      // The backup comes after every check that can refuse the write, so that a refusal writes nothing.
      if (backupState.path !== undefined && !backupState.done) {
        await writeDocx(backupState.path, backupSource);
        backupState.done = true;
        printStderr(`${CLI_NAME}: note: stream backup ${file} -> ${backupState.path}`);
      }
      await writeDocx(target, finalBytes);
      lastWritten = finalBytes;
      changedByLine = false;
      await recordBatchRevision({ file, target, parser, message: `batch (stream): ${batchesApplied} batch(es)`, noHistory: opts.noHistory === true });
      revision += 1;
      return { ok: true };
    } catch (err: unknown) {
      const rawMsg = err instanceof Error ? err.message : String(err);
      const code = inferBatchCode(err, 'E_VALIDATION');
      return {
        ok: false,
        code,
        message: rewriteMcpRemedies(cleanCliMessage(rawMsg)),
        // A refusal that says what to do keeps its own advice.
        remedy: rewriteMcpRemedies((err as { remedy?: string }).remedy || 'check the output path is writable, then retry'),
      };
    }
  };

  /** Route one batch line through the CLI gate + engine (no disk write). */
  const applyBatchLine = async (rawLine: string): Promise<{ ok: true; appliedCount: number } | StreamBatchFailure> => {
    let opsFile: OpsFile;
    try {
      opsFile = parseOpsFile(rawLine);
    } catch (err: unknown) {
      return {
        code: inferBatchCode(err, 'E_VALIDATION'),
        message: rewriteMcpRemedies(cleanCliMessage(err instanceof Error ? err.message : String(err))),
        remedy: 'pass one batch per line: a bare operations array or { "operations": [ ... ] } as JSON',
        rollbackTriggered: false,
      };
    }
    let engineOps: unknown[];
    let clearCount = 0;
    try {
      ({ ops: engineOps, clearCount } = expandCliOps(opsFile.operations));
    } catch (err: unknown) {
      return {
        code: inferBatchCode(err, 'E_VALIDATION'),
        message: rewriteMcpRemedies(cleanCliMessage(err instanceof Error ? err.message : String(err))),
        rollbackTriggered: false,
      };
    }
    const clearOnly = engineOps.length === 0 && clearCount > 0;
    let batchData:
      | { operations: unknown[]; sequential?: boolean; maxRatio?: number; maxUncompressedBytes?: number }
      | null = null;
    if (!clearOnly) {
      const checked = BatchOperationsSchema.safeParse({
        operations: engineOps,
        ...(opsFile.sequential !== undefined ? { sequential: opsFile.sequential } : {}),
        ...(opsFile.maxRatio !== undefined ? { maxRatio: opsFile.maxRatio } : {}),
        ...(opsFile.maxUncompressedBytes !== undefined ? { maxUncompressedBytes: opsFile.maxUncompressedBytes } : {}),
        ...(opts.sequential !== undefined ? { sequential: opts.sequential } : {}),
      });
      if (!checked.success) {
        const detail = checked.error.issues
          .slice(0, 3)
          .map((iss) => `${iss.path.join('.') || '(root)'}: ${iss.message}`)
          .join('; ');
        const isQuota = checked.error.issues.some(
          (iss) =>
            iss.code === 'too_big' &&
            iss.path.length === 1 &&
            String(iss.path[0] ?? '') === 'operations'
        );
        const code: 'E_VALIDATION' | 'E_QUOTA' = isQuota ? 'E_QUOTA' : 'E_VALIDATION';
        return {
          code,
          message: `invalid operations: ${detail}.`,
          remedy:
            code === 'E_QUOTA'
              ? 'split into batches of <= 500 operations (sequential:true) and retry'
              : chartTypeSchemaRemedy(detail) ??
                chartHoleSizeSchemaRemedy(detail) ??
                operationIssueRemedy(engineOps, checked.error.issues, { pointer: BATCH_SCHEMA_POINTER }) ??
                'single edit = 1-item batch with canonical shapes',
          rollbackTriggered: false,
        };
      }
      batchData = checked.data;
    }
    const fileCeilings: ZipCeilingOverrides =
      batchData !== null
        ? {
            ...(batchData.maxRatio !== undefined ? { maxRatio: batchData.maxRatio } : {}),
            ...(batchData.maxUncompressedBytes !== undefined ? { maxUncompressedBytes: batchData.maxUncompressedBytes } : {}),
          }
        : {};
    const mergedCeilings: ZipCeilingOverrides = {
      ...(fileCeilings.maxRatio !== undefined ? { maxRatio: fileCeilings.maxRatio } : {}),
      ...(fileCeilings.maxUncompressedBytes !== undefined ? { maxUncompressedBytes: fileCeilings.maxUncompressedBytes } : {}),
      ...(flagCeilings.maxRatio !== undefined ? { maxRatio: flagCeilings.maxRatio } : {}),
      ...(flagCeilings.maxUncompressedBytes !== undefined ? { maxUncompressedBytes: flagCeilings.maxUncompressedBytes } : {}),
    };
    // A line is all or nothing: the reset of clearDoc is taken back when the rest of the line fails.
    const before = { parser, engine };
    const takeBack = () => {
      parser = before.parser;
      engine = before.engine;
    };
    try {
      if (clearCount > 0) {
        // Body reset runs against current resident bytes, then the session
        // is rebuilt from the cleared package (same reset, resident form).
        const clearedBytes = clearDocumentBody(parser.rezip({ reproducible }));
        const fresh = await withZipCeilingEnv(mergedCeilings, () => new DocxParser(clearedBytes, macroOpts));
        const freshAst = await withGatedEngineOutput(out, () => fresh.getAST());
        parser = fresh;
        engine = new OperationEngine(freshAst, fresh, opts.styleGuide !== undefined ? { styleGuide: opts.styleGuide } : undefined);
      }
      if (engineOps.length === 0) {
        if (clearCount > 0) changedByLine = true;
        return { ok: true, appliedCount: clearCount };
      }
      const input = batchData as {
        operations: unknown[];
        sequential?: boolean;
      };
      const res = await withZipCeilingEnv(mergedCeilings, () =>
        withGatedEngineOutput(out, () =>
          engine.executeBatch({
            operations: input.operations as unknown as Parameters<OperationEngine['executeBatch']>[0]['operations'],
            sequential: input.sequential,
            ...(opts.allowedDir !== undefined ? { allowedDir: opts.allowedDir } : {}),
          })
        )
      );
      if (!res.success) {
        takeBack();
        return { ...describeStreamEngineFailure(res), rollbackTriggered: res.rollbackTriggered };
      }
      if (res.appliedCount + clearCount > 0) changedByLine = true;
      return { ok: true, appliedCount: res.appliedCount + clearCount };
    } catch (err: unknown) {
      takeBack();
      const rawMsg = err instanceof Error ? err.message : String(err);
      const code = inferBatchCode(err, 'E_VALIDATION');
      const remedy =
        code === 'E_LIMIT'
          ? (extractEngineRemedy(rawMsg) ??
            'raise ASTRA_MAX_RATIO / --max-ratio or ASTRA_MAX_UNCOMPRESSED_BYTES / --max-uncompressed-bytes above the observed value, or use a smaller document')
          : code === 'E_SANDBOX'
            ? (extractEngineRemedy(rawMsg) ?? readErrRemedyProp(err) ?? 'check the sandbox temp dir is usable, then retry')
            : code === 'E_CONFLICT' && readErrRemedyProp(err) !== undefined
              ? readErrRemedyProp(err)
              : rawMsg.includes('--allow-macros')
                ? undefined
                : 're-inspect ids via `astra inspect` (or `astra search <docx> <text>` to locate text, `anchor:end` to append) and retry. Nothing was written';
      return {
        code,
        message: rewriteMcpRemedies(cleanCliMessage(rawMsg)),
        ...(remedy !== undefined ? { remedy } : {}),
        rollbackTriggered: false,
      };
    }
  };

  const emitSummary = (exitCode: number, reason?: string, styleWarnings: StyleLine[] = []): void => {
    emit({
      ok: exitCode === EXIT_OK,
      control: 'eof',
      batchesApplied,
      batchesFailed,
      revision,
      exitCode,
      ...(reason !== undefined ? { reason } : {}),
      ...(styleWarnings.length > 0 ? { styleWarnings } : {}),
    });
  };

  /** Record a failed line; returns true when the session must stop reading. */
  const noteLineFailure = (index: number, failure: StreamBatchFailure): boolean => {
    batchesFailed += 1;
    consecutiveFailures += 1;
    const reason = breakerTripped() ? 'max_errors_exceeded' : undefined;
    const said = splitRemedy(failure.message);
    emit({
      ok: false,
      index,
      code: failure.code,
      error: said.error,
      ...(failure.remedy ?? said.remedy ? { remedy: failure.remedy ?? said.remedy } : {}),
      rollbackTriggered: failure.rollbackTriggered,
      ...(reason !== undefined ? { reason, consecutiveFailures } : {}),
    });
    stderrLine(failure.code, failure.message, failure.remedy);
    return reason !== undefined || onError === 'abort';
  };

  let earlyStop: 'aborted' | 'max_errors_exceeded' | 'save_failed' | null = null;
  for await (const raw of lines) {
    if (raw.trim() === '') continue;
    lineIndex += 1;
    const index = lineIndex;
    let parsed: unknown;
    try {
      parsed = JSON.parse(raw);
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : String(err);
      if (noteLineFailure(index, {
        code: 'E_VALIDATION',
        message: `line is not valid JSON: ${rewriteMcpRemedies(cleanCliMessage(msg))}`,
        remedy: 'pass one batch per line: a bare operations array or { "operations": [ ... ] } as JSON',
        rollbackTriggered: false,
      })) {
        earlyStop = breakerTripped() ? 'max_errors_exceeded' : 'aborted';
        break;
      }
      continue;
    }
    // Controls live in their own namespace: only {"control":"save"} is a
    // control. Anything action-shaped (including {"action":"save"}) is an
    // op batch and fails through the normal op path, never a checkpoint.
    if (parsed !== null && typeof parsed === 'object' && !Array.isArray(parsed) && 'control' in parsed) {
      const rec = parsed as Record<string, unknown>;
      if (rec['control'] !== 'save' || Object.keys(rec).length !== 1) {
        if (noteLineFailure(index, {
          code: 'E_VALIDATION',
          message: `unknown stream control ${JSON.stringify(String(rec['control']))}: only {"control":"save"} checkpoints.`,
          remedy: 'send {"control":"save"} to flush to disk and stay resident; EOF saves once and exits',
          rollbackTriggered: false,
        })) {
          earlyStop = breakerTripped() ? 'max_errors_exceeded' : 'aborted';
          break;
        }
        continue;
      }
      const saved = await flushToDisk();
      if (!saved.ok) {
        emit({ ok: false, control: 'save', index, code: saved.code, error: splitRemedy(saved.message).error, remedy: saved.remedy });
        stderrLine(saved.code, saved.message, saved.remedy);
        earlyStop = 'save_failed';
        break;
      }
      emit({ ok: true, control: 'save', index, revision });
      continue;
    }
    const applied = await applyBatchLine(raw);
    if (!('ok' in applied && applied.ok === true)) {
      if (noteLineFailure(index, applied as StreamBatchFailure)) {
        earlyStop = breakerTripped() ? 'max_errors_exceeded' : 'aborted';
        break;
      }
      continue;
    }
    batchesApplied += 1;
    consecutiveFailures = 0;
    emit({ ok: true, index, appliedCount: (applied as { appliedCount: number }).appliedCount, revision });
  }

  if (earlyStop !== null) {
    // Abort / breaker / failed checkpoint: resident state is discarded by
    // simply not flushing (no panic-flush). Disk stays at the last
    // checkpoint, byte-identical to open when there was none.
    emitSummary(EXIT_FAIL, earlyStop, await styleReport({ ...out, json: true }, docx, undefined, opts.styleGuideWarnings));
    return EXIT_FAIL;
  }
  const saved = await flushToDisk();
  if (!saved.ok) {
    emit({
      ok: false,
      control: 'eof',
      code: saved.code,
      error: splitRemedy(saved.message).error,
      remedy: saved.remedy,
      batchesApplied,
      batchesFailed,
      revision,
      exitCode: EXIT_FAIL,
    });
    stderrLine(saved.code, saved.message, saved.remedy);
    return EXIT_FAIL;
  }
  const exitCode = batchesFailed === 0 ? EXIT_OK : EXIT_FAIL;
  // The findings ride the summary line: nothing else is written to the stream of acks.
  const written = opts.styleGuide !== undefined ? await fsp.readFile(target).catch(() => docx) : docx;
  emitSummary(exitCode, undefined, await styleReport({ ...out, json: true }, written, opts.styleGuide, opts.styleGuideWarnings, macroOpts));
  return exitCode;
}
