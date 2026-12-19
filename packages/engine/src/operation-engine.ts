import { checkDrift, driftBefore, type DriftBefore } from './debug/dom-drift';
import { elementsNamed } from './ooxml/elements-named';
import type { RevisionResolution, UnresolvedRevision } from './ooxml/revisions';
import { fitAskedMedia, forgetMediaFit } from './operations/media-fit';
import { withPalette } from './operations/colour';
import { keepPageCounts } from './operations/page-counts';
import { runInsertInCell } from './operations/cell-insert';
import { runDrawingInPart, runOnPartTable } from './operations/part-drawing';
import { placeholderOf, preparePlaceholder } from './operations/placeholder';
import { listPlaceholders, planFill, type PlaceholderHit } from './placeholders';
import type { DrawingUseBefore } from './ooxml/prune-unused-parts';
import { DocumentAST, checksumOnRead, cloneAST, calculateNodeChecksumSync, type Node as DocumentNode } from './ast';
import { refreshAstInPlace, sameXml } from './ast-refresh';
import { nameSections, reconcileSections } from './parser/sections';
import { stampWordIds } from './ooxml/word-ids';
import { DocxParser } from './parser';
import type { OperationInput } from './operation-schema';
import { getEngineErrorCode, libraryRemedy, toError } from './errors';
import { BaseOperation, assertNoCellAddress, findNode, parseCellAddress, syncCellStandIns, validateVersion } from './operations/base';
import { ReplaceOperation, executeReplace } from './operations/replace';
import { StyleOperation, executeStyle, unknownStyleKeyWarnings } from './operations/style';
import { ClearFormatOperation, executeClearFormat } from './operations/clearFormat';
import { DeleteOperation, executeDelete } from './operations/delete';
import { InsertOperation, ParaIdScanCache, executeInsert, stampMissingParaIds } from './operations/insert';
import { MoveOperation, executeMove } from './operations/move';
import { TableOperation, executeTable } from './operations/table';
import { SectionOperation, executeSection, sectionBreakNode } from './operations/section';
import { PageSetupOperation, executePageSetup } from './operations/pageSetup';
import { NamedStyleOperation, executeNamedStyle } from './operations/namedStyle';
import { FieldOperation, executeField } from './operations/field';
import { EquationOperation, executeEquation, cellFormulas, equationOf, equationProblem } from './operations/equation';
import { ListOperation, executeList } from './operations/list';
import { HeaderFooterOperation, executeHeaderFooter, snapshotParts, trackPartChange, unreachedSectionWarnings, followEvenPages, hasEvenPagePart, writesEvenPagePart } from './operations/headerFooter';
import { ChartOperation, executeChart, type ChartStaleBodyRef, type ChartUpdateReport } from './operations/chart';
import { executeReplacePicture, fillPicturePlace, listPicturePlaces, newPicturePlace, type PictureSource } from './operations/picture-place';
import { ImageOperation, executeImage } from './operations/image';
import { CalloutOperation, executeCallout } from './operations/callout';
import { CommentOperation, executeComment } from './operations/comment';
import { TrackedChangeOperation, executeTrackedChange } from './operations/trackedChange';
import { FootnoteOperation, EndnoteOperation, executeFootnote, executeEndnote } from './operations/footnote';
import { WatermarkOperation, executeWatermark } from './operations/watermark';
import { PageBorderOperation, executePageBorder } from './operations/pageBorder';
import { CoverPageOperation, coverPageOperations } from './operations/coverPage';
import { anchoredByAlias, keepInAnchorSection } from './operations/after-point';
import { applyGuideHeadingStyles, mentionsGuidedHeading } from './style-guide/apply-headings';
import { replaceEverywhere, replacesInDocument, runOnHeaderFooterParagraph, snapshotPartParagraphTexts } from './operations/part-paragraphs';
import { anchorAliasOf } from './anchor-alias';
import { resolveTableSelectors } from './table-selector';
import { HyperlinkOperation, executeHyperlink } from './operations/hyperlink';
import { MetadataOperation, executeMetadata } from './operations/metadata';
import type { StyleGuideConfig } from './style-guide/types';
import { rowCells, tableRows } from './ooxml/table-grid';
import { ADDS_CONTENT, NOT_RECORDED_YET, revisionStampOf, trackingEntryOf, trackingKeyOf, trackingRequested, type NotTracked } from './tracking-policy';
import { applyDocumentIdentity, syncTitleStyleFields } from './document-title';
import { blockFacts, blockType } from './parser/block-facts';
import { noteMarkOrder, orderNotesAfter } from './operations/note-order';
import { listNewFonts, unlistedFonts } from './operations/font-table';
import { trackPropertyChanges } from './ooxml/property-tracker';
import { trackAddedContent, trackSectionBreak } from './ooxml/content-tracker';
import { takeRevisionId } from './ooxml/revision-ids';
import { brokenReferences, fieldValues, renumberFields, unlinkReference, type NumberingContext } from './operations/numbering';
import { stylesFromDom } from './ooxml/heading-level';
import { XMLSerializer } from '@xmldom/xmldom';
import { textWithMath } from './ooxml/math-text';

/**
 * Track-B engine quotas (single source of truth).
 * - maxOps: hard cap per batch (stall/OOM guard, mirrors S1B_MAX_OPERATIONS).
 * - maxBytes: hard cap on the JSON-serialized batch payload (OOM guard).
 * - maxSteps: optional per-request step budget (positive integer, NO ceiling;
 *   omitted = unbounded, loops end by natural completion/abort). Only an
 *   explicitly-passed maxSteps is validated (>= 1 integer, E_QUOTA otherwise).
 *   ENGINE_MAX_STEPS (25) remains as a DOCUMENTED DEFAULT HINT ONLY for
 *   callers that want a suggestion — it enforces nothing. Violations throw
 *   EngineQuotaError ([E_QUOTA] with remedy) — never a silent partial apply,
 *   never null.
 */
export const ENGINE_MAX_OPS = 500;
export const ENGINE_MAX_BYTES = 200 * 1024 * 1024;
/** Documented default hint only (25) — NOT an enforced ceiling. Omit maxSteps for unbounded. */
export const ENGINE_MAX_STEPS = 25;

/**
 * Thrown when a request is over a limit that the engine enforces, such as the number of operations in a batch or the size of a document.
 * `code` is `E_QUOTA`. `remedy` says what to change. It is never worth retrying unchanged.
 */
export class EngineQuotaError extends Error {
  readonly code = 'E_QUOTA' as const;
  readonly remedy: string;
  readonly retryable = false as const;
  constructor(message: string, remedy: string) {
    super(`[E_QUOTA] ${message} Remedy: ${remedy}`);
    this.name = 'EngineQuotaError';
    this.remedy = remedy;
  }
}

/**
 * Thrown when an input is not valid: a malformed operation, an unknown template or an argument out of range.
 * `code` is `E_VALIDATION`. `remedy` says how to fix the input. It is never worth retrying unchanged.
 */
export class EngineValidationError extends Error {
  readonly code = 'E_VALIDATION' as const;
  readonly remedy: string;
  readonly retryable = false as const;
  constructor(message: string, remedy: string) {
    super(`[E_VALIDATION] ${message} Remedy: ${remedy}`);
    this.name = 'EngineValidationError';
    this.remedy = remedy;
  }
}

interface StructuralViolation {
  element: Element;
  kind: string;
  message: string;
  remedy: string;
}

/** Faults found before a batch ran: the offending element and the kinds of fault it had. */
type StructuralBaseline = Map<Element, Set<string>>;

/**
 * Single-envelope throw for structural refusals: the message text stays
 * byte-identical (callers match on it), while `.code`/`.remedy` ride along
 * as machine props so serializers and HTTP mappers stop message-parsing.
 */
function structuralRefusal(message: string, remedy: string): Error {
  return Object.assign(new Error(message), { code: 'E_VALIDATION' as const, remedy, retryable: false as const });
}

/** Measures the JSON wire bytes of a batch payload (throws E_VALIDATION when unserializable). */
export function measureBatchBytes(operations: readonly BaseOperation[]): number {
  let serialized: string;
  try {
    serialized = JSON.stringify(operations) ?? '';
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    throw new EngineValidationError(
      `Batch operations are not JSON-serializable (${msg}).`,
      'pass plain JSON operations only (no functions, circular refs, or BigInt); re-read ids via inspect_document and retry.'
    );
  }
  try {
    return Buffer.byteLength(serialized, 'utf8');
  } catch {
    return serialized.length;
  }
}

/** Enforces maxOps/maxBytes/maxSteps. Returns ok:true or throws E_QUOTA/E_VALIDATION with remedy. */
export function assertEngineQuotas(
  operations: readonly BaseOperation[],
  maxSteps?: number
): { ok: true } {
  if (!Array.isArray(operations) || operations.length === 0) {
    throw new EngineValidationError(
      '"operations" must be a non-empty array.',
      "pass { operations: [{ action: 'replace', target: '<nodeId>', text: '...' }], sequential: true }; single edit = 1-item batch."
    );
  }
  if (operations.length > ENGINE_MAX_OPS) {
    throw new EngineQuotaError(
      `"operations" length ${operations.length} exceeds cap ${ENGINE_MAX_OPS}.`,
      `split into batches of <= ${ENGINE_MAX_OPS} operations (sequential:true, in document order) and retry; single edit = 1-item batch.`
    );
  }
  const bytes = measureBatchBytes(operations);
  if (bytes > ENGINE_MAX_BYTES) {
    throw new EngineQuotaError(
      `Batch payload ${bytes} bytes exceeds cap ${ENGINE_MAX_BYTES} bytes.`,
      'split the batch (fewer ops, smaller text/fileData per op), or attach large media by file path instead of inline base64, and retry.'
    );
  }
  if (maxSteps !== undefined) {
    if (!Number.isInteger(maxSteps) || maxSteps < 1) {
      throw new EngineQuotaError(
        `maxSteps ${String(maxSteps)} must be a positive integer.`,
        'pass maxSteps as a positive integer (>= 1) or omit it for unbounded; loops end by natural completion/abort.'
      );
    }
  }
  return { ok: true };
}

/**
 * A batch of operations and the options that control how it runs. Pass it to `OperationEngine.executeBatch`.
 */
export interface BatchPayload {
  /**
   * Typed operations: an unknown `action`, an unknown field or a missing required field is a compile error.
   * For data that arrives untyped (JSON, a request, a model) call `parseBatch()` first.
   */
  operations: OperationInput[];
  /**
   * The operations run in the order that you list them. Pass `false` to run them in a fixed order that avoids conflicts between operation kinds instead:
   * then every operation runs and every failure is reported. Either way a batch with a failure is rolled back as a whole.
   */
  sequential?: boolean;
  /**
   * The folder that image `filePath` reads may come from. It wins over `OperationEngineOptions.allowedDir`. Without either, an image `filePath` that is relative throws `E_SANDBOX`.
   * A batch with no `filePath` never reads the file system.
   */
  allowedDir?: string;
  /** The most steps that one request may take, as a positive integer. There is no limit when it is omitted. */
  maxSteps?: number;
  /**
   * Try the batch and change nothing. The batch is validated and applied in memory, and then everything is put back: the package, the AST and the history. `success` and `appliedCount` describe that attempt,
   * `preview` lists the nodes it would change, and `dryRunBytes` holds the resulting package so that you can validate it yourself (when a parser is attached).
   * A failure is the same as in a normal batch: `success` is false and nothing is kept.
   */
  dryRun?: boolean;
  /** Emitted per applied operation plus a terminal 'completed'/'error' event. */
  onProgress?: (processed: number, total: number, status: string) => void;
  /**
   * New blocks keep the ids their operations gave them. For a composer that runs several batches which name each other's blocks; it gives them their saved ids when it is done.
   *
   * @internal
   */
  keepIds?: boolean;
}

/**
 * One node that a `dryRun` batch would change. `before` is its text now and `after` its text after the batch. `before` is `null` for a new node, and `after` is `null` for a deleted one.
 */
export interface DryRunPreview {
  nodeId: string;
  before: string | null;
  after: string | null;
}

/**
 * What `executeBatch` returns. `success` says whether every operation applied, and when it is false `errors` say which failed and why, and `rollbackTriggered` is true. The other fields report tracked changes, skipped ids, advice, package clean-up and chart updates.
 */
export interface ExecutionResult {
  /** Set by compose on a document made from a built-in template: whether its sample body was replaced or the content was appended after it. */
  sampleBody?: 'replaced' | 'appended';
  success: boolean;
  appliedCount: number;
  errors: { operationIndex: number; error: string; hint?: string; remedy?: string; libraryRemedy?: string }[];
  rollbackTriggered: boolean;
  /** The ids that a delete skipped because they were not in the document. Without `strict`, a missing target is not a failure. */
  skippedIds: string[];
  /**
   * For each operation, in the order given, the ids of the blocks it made and that are still there, in document order. Empty for every
   * operation of a batch that changed nothing (a failed one, or a dry run).
   */
  createdByOperation: string[][];
  /**
   * Tables whose id changed, from the old id to the new one: a table is named by the first paragraph of its first cell, so removing the
   * first row or column, or putting one before it, renames it. The old id is valid until the batch ends.
   */
  renamedIds?: Record<string, string>;
  /** Advisory table warnings (e.g. low-contrast fills). Additive, never a failure. */
  warnings: string[];
  /** Tracked changes (insertions and deletions) that are still pending in the document after the batch. */
  revisionsPending: number;
  revisionResolution?: RevisionResolution;
  /** Every revision id created by tracked edits in this batch, in operation order. */
  revisionIds?: number[];
  /** Edits that were applied without a revision mark because Word has none for them (comments, bookmarks, style definitions, document properties), also when the operation asked for `trackChanges`. Absent when none. */
  notTracked?: NotTracked[];
  /** What to do about the pending tracked changes. Present only when `revisionsPending` is above 0. */
  revisionsRemedy?: string;
  /** How many of the pending tracked changes this batch tried to accept or reject and could not. Absent when none. */
  revisionsUnresolved?: number;
  /** Package parts removed because this batch left them unreachable (a deleted chart's part and workbook, a deleted picture's file). Absent when none. */
  prunedParts?: string[];
  /** Why the package cleanup after a delete did not run or was refused. The save is unaffected. Absent when nothing went wrong. */
  cleanupSkipped?: string;
  /** Defects the file already had that the cleanup saw and left alone (a relationship to a missing part). Absent when none. */
  existingDefects?: string[];
  /** Paragraphs that mention a chart that this batch changed, as `{ nodeId, preview }`. Advice only; it never fails a batch. */
  possiblyStaleBodyRefs: ChartStaleBodyRef[];
  /** One entry per chart update: in-place or rebuilt, what happened to the workbook, and what a rebuild did not keep. Absent when no chart was updated. */
  chartUpdates?: ChartUpdateReport[];
  /** Compose: where the document title was taken from when it was still a template placeholder. */
  titleSetFrom?: string;
  /**
   * Compose: the placeholders still in the document after it, such as the `[Client or audience]` of a template's cover or a Word content
   * control without a value. Fill one with `replace`, its `target` and `find` set to its `text`. Absent when there is none.
   */
  placeholdersRemaining?: PlaceholderHit[];
  /** True when this result is from a `dryRun` batch: the batch was applied in memory and then undone, and nothing was kept. */
  dryRun?: boolean;
  /** Affected nodes, populated only for a successful dryRun batch. */
  preview?: DryRunPreview[];
  /** The package as it would be after the batch, for you to validate. It is present only when a parser is attached and the `dryRun` batch succeeded. */
  dryRunBytes?: Buffer;
}

/**
 * R-1: builds the pending-revisions remedy. Present only when count > 0.
 * Purely advisory — never flips trackChanges defaults, never auto-accepts.
 *
 * With `unresolved` (FX-07) the remedy describes what a resolution attempt could not do, and does
 * not tell the caller to run acceptAll again: a second run cannot resolve the same revisions.
 */
export function revisionsRemedy(count: number, unresolved?: readonly UnresolvedRevision[]): string | undefined {
  if (!Number.isFinite(count) || count <= 0) return undefined;
  const n = Math.floor(count);
  const list = unresolved ?? [];
  const stuck = Math.min(n, list.reduce((sum, item) => sum + item.count, 0));
  if (stuck <= 0) {
    return (
      `Document has ${n} pending tracked change(s) — exports/PDFs will show redline markup. ` +
      `Remedy: run { action: 'trackedChange', operation: 'acceptAll' } to accept, ` +
      `or sanitize --accept-all-revisions before shipping a redline-free file.`
    );
  }
  const shown = list.slice(0, 5).map(item =>
    `${item.kind} x${item.count}${item.nodeId ? ` at ${item.nodeId}` : ''} (${item.reason})`).join('; ');
  const more = list.length > 5 ? `; and ${list.length - 5} more` : '';
  const free = n - stuck;
  return (
    `Document still has ${n} tracked change(s). ` +
    `${stuck} cannot be resolved automatically: ${shown}${more}. ` +
    `Running acceptAll or rejectAll again does not resolve them. ` +
    (free > 0 ? `The other ${free} are not blocked. ` : '') +
    `Resolve the listed revisions in Word, or edit the named paragraphs so the revision no longer applies, ` +
    `before shipping a redline-free file. See revisionResolution.unresolved for each reason.`
  );
}

/**
 * Sets revisionsPending, revisionsUnresolved and revisionsRemedy from the live document and the
 * batch's resolution, so every exit path reports the same way.
 */
function applyRevisionReport(result: ExecutionResult, pending: number, resolution: RevisionResolution | undefined): void {
  result.revisionsPending = pending;
  const stuck = Math.min(pending, (resolution?.unresolved ?? []).reduce((sum, item) => sum + item.count, 0));
  if (stuck > 0) result.revisionsUnresolved = stuck; else delete result.revisionsUnresolved;
  const remedy = revisionsRemedy(pending, resolution?.unresolved);
  if (remedy) result.revisionsRemedy = remedy; else delete result.revisionsRemedy;
}

/**
 * The text of an error for `errors[].error`: the message, which names the problem and the fix. The stack, with the local file paths of the
 * machine that ran it, is added only when the `ASTRA_DEBUG` environment variable is set.
 */
function errorText(err: unknown, message: string): string {
  return process.env.ASTRA_DEBUG && err instanceof Error && err.stack ? err.stack : message;
}

/** The words by which compose, which writes the formulas itself afterwards, knows the warning about formula signs. */
export const LITERAL_FORMULA_WARNING = 'wrote the formula signs as typed';

/**
 * Says that `\(…\)` and `$$…$$` in the text of a paragraph or a note were written as typed: table cells and Markdown read them as formulas,
 * so a caller who expects the same here gets a page with the signs on it.
 */
function literalFormulaWarnings(op: BaseOperation): string[] {
  const action = op.action as string;
  const fields = op as unknown as { type?: unknown; text?: unknown; markdown?: unknown; params?: { text?: unknown; mdText?: boolean; markdown?: unknown } };
  // Markdown from compose, and text that asks for it, is read as Markdown, formulas with it.
  if (fields.params?.mdText || fields.markdown === true || fields.params?.markdown === true) return [];
  const writesText = action === 'replace' || action === 'footnote' || action === 'endnote' || (action === 'insert' && fields.type === 'paragraph');
  const text = fields.text ?? fields.params?.text;
  if (!writesText || typeof text !== 'string' || !/\\\(.+?\\\)|\\\[.+?\\\]|\$\$.+?\$\$/s.test(text)) return [];
  return [`${action} ${LITERAL_FORMULA_WARNING}: it does not read \\(…\\) or $$…$$. For a formula in a sentence pass markdown: true; for one on its own line use action equation.`];
}

/** Extracts advisory warnings from a routed op result (table/callout ops). */
function collectRouteWarnings(routeOut: unknown): string[] {
  const raw: unknown = (routeOut as Record<string, unknown> | null | undefined)?.['warnings'];
  if (!Array.isArray(raw)) return [];
  return (raw as unknown[]).filter((v: unknown): v is string => typeof v === 'string' && v.length > 0);
}

/** Extracts advisory chart stale-refs from a routed op result (chart updates only). */
function collectStaleBodyRefs(routeOut: unknown): ChartStaleBodyRef[] {
  const raw: unknown = (routeOut as Record<string, unknown> | null | undefined)?.['possiblyStaleBodyRefs'];
  if (!Array.isArray(raw)) return [];
  return (raw as unknown[]).filter((v: unknown): v is ChartStaleBodyRef => {
    if (typeof v !== 'object' || v === null) return false;
    const r = v as Record<string, unknown>;
    return typeof r['nodeId'] === 'string' && typeof r['preview'] === 'string';
  });
}

/** Snapshots node id -> text for the whole AST (dryRun before/after image). */
/** A sentence that quotes the old id of a renamed block, or a cell of it, with the new id. */
function nameInText(text: string, named: Record<string, string>): string {
  return text.replace(/(['"`])([\w-]+)((?::r\d+c\d+)?)\1/g, (all, quote: string, id: string, cell: string) =>
    Object.prototype.hasOwnProperty.call(named, id) ? `${quote}${named[id]}${cell}${quote}` : all);
}

/** Puts the new ids of renamed blocks wherever a batch result names them. */
export function nameInResult(result: ExecutionResult, named: Record<string, string>): void {
  for (const made of result.createdByOperation) made.splice(0, made.length, ...made.map((id) => named[id] ?? id));
  result.warnings = result.warnings.map((warning) => nameInText(warning, named));
  for (const ref of result.possiblyStaleBodyRefs) ref.nodeId = named[ref.nodeId] ?? ref.nodeId;
}

const blockIds = (ast: DocumentAST): Set<string> => new Set(ast.sections.flatMap((section) => section.nodes.map((node) => node.id)));

function snapshotNodeText(ast: DocumentAST): Map<string, string> {
  const out = new Map<string, string>();
  for (const section of ast.sections ?? []) {
    for (const n of section.nodes ?? []) {
      if (typeof n.id === 'string' && n.id && !out.has(n.id)) {
        out.set(n.id, n.metadata?.text ?? '');
      }
    }
  }
  return out;
}

/**
 * Ids a batch addresses, in document order. Ops declare their nodes via
 * target/anchor/id (top level or under params); the start/end aliases
 * resolve to the first/last live id at capture time. A node addressed by
 * an op counts as affected even when its text ends up unchanged (a
 * style-only op touches no text), so dryRun previews stay honest about
 * which nodes the batch reached.
 */
function collectBatchTouchedIds(ops: BaseOperation[], ast: DocumentAST): string[] {
  const order: string[] = [];
  for (const section of ast.sections ?? []) {
    for (const n of section.nodes ?? []) {
      if (typeof n.id === 'string' && n.id) order.push(n.id);
    }
  }
  const seen = new Set<string>();
  const touch = (raw: unknown): void => {
    if (typeof raw !== 'string' || raw.length === 0) return;
    let resolved = raw;
    const alias = anchorAliasOf(raw);
    if (alias === 'start') resolved = order[0] ?? raw;
    else if (alias === 'end') resolved = order[order.length - 1] ?? raw;
    else {
      // A cell address (t_001:r2c3) touches its table.
      const cell = parseCellAddress(raw);
      if (cell && order.includes(cell.tableId)) resolved = cell.tableId;
    }
    if (!seen.has(resolved)) seen.add(resolved);
  };
  for (const op of ops) {
    const fields = op as unknown as Record<string, unknown>;
    touch(fields['target']);
    touch(fields['anchor']);
    touch(fields['id']);
    const params: unknown = fields['params'];
    if (typeof params === 'object' && params !== null) {
      const rec = params as Record<string, unknown>;
      touch(rec['target']);
      touch(rec['anchor']);
      touch(rec['id']);
    }
  }
  return [...seen];
}

/**
 * Builds the dryRun preview: created nodes (before=null), deleted nodes
 * (after=null), text-changed nodes, plus touched-but-unchanged nodes with
 * before===after. Ordering follows the post-batch document, with deletions
 * appended in pre-batch order.
 */
function buildDryRunPreview(
  before: Map<string, string>,
  touched: string[],
  ast: DocumentAST,
  beforeParts?: Map<string, string> | null,
  parser?: DocxParser
): DryRunPreview[] {
  const after = snapshotNodeText(ast);
  const touchedSet = new Set(touched);
  const out: DryRunPreview[] = [];
  for (const [id, afterText] of after) {
    if (!before.has(id)) {
      out.push({ nodeId: id, before: null, after: afterText });
    } else {
      const beforeText = before.get(id) as string;
      if (beforeText !== afterText || touchedSet.has(id)) {
        out.push({ nodeId: id, before: beforeText, after: afterText });
      }
    }
  }
  for (const [id, beforeText] of before) {
    if (!after.has(id)) out.push({ nodeId: id, before: beforeText, after: null });
  }
  if (beforeParts && parser) {
    for (const [id, afterText] of snapshotPartParagraphTexts(parser)) {
      const beforeText = beforeParts.get(id);
      if (beforeText !== undefined && beforeText !== afterText) {
        out.push({ nodeId: id, before: beforeText, after: afterText });
      }
    }
  }
  return out;
}

/**
 * Construction-time options for the operation engine.
 */
export interface OperationEngineOptions {
  /** The folder that image `filePath` reads may come from. A `BatchPayload.allowedDir` wins over it. Without either, an image `filePath` that is relative throws `E_SANDBOX`. */
  allowedDir?: string;
  /**
   * The style guide in use. It gives table, chart, callout and code-block operations their values for the parameters that you leave out. An explicit parameter always wins over the guide,
   * and the guide wins over the built-in value. When an explicit value clashes with the guide, you get a warning and the explicit value is used. A guide colours only the chart series that have no colour.
   * With no guide, the built-in values apply. Replace the guide with `setStyleGuide`.
   */
  styleGuide?: StyleGuideConfig;
  /**
   * Write the guide's heading colours, weights and font into the Heading 1 and Heading 2 styles when a heading is inserted (default true).
   * A compose that was given no guide of its own uses the built-in guide for tables and callouts and sets this to false, so a template keeps its designed styles.
   */
  guideHeadingStyles?: boolean;
}

/** Actions that edit inside a block: no section break, and so no section or page setup, changes with them. */
const WITHIN_BLOCK_ACTIONS: ReadonlySet<string> = new Set(['replace', 'style', 'clearFormat', 'namedStyle', 'comment', 'bookmark', 'hyperlink', 'footnote', 'endnote']);
/** Inserts that add blocks and no section break. Where the break of the anchor moves to the new block, the engine notes it. */
const BLOCK_INSERT_TYPES: ReadonlySet<string> = new Set(['paragraph', 'table', 'divider', 'horizontalRule', 'image', 'chart']);

/**
 * Applies operations to an open document. Make one from the document's AST and its parser, then call `executeBatch`:
 *
 * ```ts
 * const parser = new DocxParser(buffer);
 * const engine = new OperationEngine(await parser.getAST(), parser);
 * const result = await engine.executeBatch({ operations: [{ action: 'replace', target: id, text: 'New text' }] });
 * ```
 *
 * A batch is all or nothing: when one operation fails, none of the batch is applied and `result.rollbackTriggered` is true.
 * Pass `{ styleGuide }` as the third constructor argument to give omitted table, callout and chart parameters their values from a style guide.
 */
export class OperationEngine {
  private ast: DocumentAST;
  private parser?: DocxParser;
  private engineAllowedDir?: string;
  private activeGuide?: StyleGuideConfig;
  private guideHeadingStyles = true;

  // Sorting order for operations to prevent conflicts during batch execution
  private sortOrder: Record<string, number> = {
    // E2: metadata touches only docProps/core.xml (never body XML), so it
    // runs first and cannot conflict with content ops.
    'metadata': 0,
    'style': 1,
    'clearFormat': 1,
    'namedStyle': 2,
    'pageSetup': 3,
    'headerFooter': 4,
    'replace': 5,
    // After the inserts, so that a placeholder that this batch writes can be filled by it.
    'fill': 7,
    'insert': 6,
    'chart': 6,
    'delete': 7,
    'move': 8,
    'section': 9,
    'table': 10,
    'comment': 11,
    'trackedChange': 12
  };

  private history: BaseOperation[] = [];
  /**
   * FX-14: accept and reject operations read and change the live document, not the model, so the model
   * is brought up to date once for a run of them instead of after each one. Set while a refresh is owed:
   * the text and version of every block before the first operation of the run. Settled before any other
   * operation, and before a batch finishes.
   */
  private owedRevisionRefresh: Map<string, { version: number; xml: string; element: Element }> | null = null;
  /** Paragraph ids in use, shared by consecutive insert operations of one batch; null whenever anything else ran. */
  private insertParaIds: ParaIdScanCache | null = null;

  constructor(ast: DocumentAST, parser?: DocxParser, options?: OperationEngineOptions) {
    this.ast = ast;
    this.parser = parser;
    this.engineAllowedDir = options?.allowedDir;
    this.activeGuide = options?.styleGuide;
    this.guideHeadingStyles = options?.guideHeadingStyles !== false;
  }

  /**
   * The style guide in use, or `undefined` when there is none. Without one, omitted parameters take the built-in values.
   *
   * @public
   */
  public getStyleGuide(): StyleGuideConfig | undefined {
    return this.activeGuide;
  }

  /**
   * Sets the style guide, or clears it when called without one.
   *
   * @public
   */
  public setStyleGuide(guide?: StyleGuideConfig): void {
    this.activeGuide = guide;
  }

  /**
   * The operations that this engine has applied so far, in order.
   *
   * @public
   */
  public getHistory(): BaseOperation[] {
    return this.history;
  }

  /**
   * Applies one operation. It throws when the operation cannot apply. Prefer `executeBatch`, which checks a whole list first and applies it as one unit.
   *
   * @public
   */
  public async execute(op: BaseOperation): Promise<{ warnings: string[] }> {
    return this.executeSync(op);
  }

  /**
   * `execute` without the promise. Nothing in an operation waits for input or output, so a new document can be built in one synchronous call.
   *
   * @internal
   */
  public executeSync(op: BaseOperation): { warnings: string[] } {
    this.insertParaIds = null;
    this.validateOperation(op);
    // Anchor 'start'/'end' resolves against the live AST at execution time.
    this.resolveAnchorAlias(op);
    // R-4: single-op live collision gate. A client `id` becomes the node id
    // verbatim on creator ops; accepting an id already live would mint two
    // nodes sharing one id (rerun doubling, second reports no created ids).
    // Q1 holds ids session-scoped, so the live AST is the authority.
    this.assertClientIdNotLive(op);
    // Track-B: single ops share the batch byte quota (fail-closed, no OOM).
    measureBatchBytes([op]);
    this.checkExpectedVersion(op);
    // OP-01: mirror the batch path — capture the full package so a failed
    // single op rewinds media/rels/styles, not just the AST. One copy of the tree serves both.
    const point = this.parser?.captureRollbackPoint();
    const snapshot = cloneAST(this.ast, point?.copyOf);
    const driftWas = driftBefore(this.ast);
    const versionsBefore = this.blockVersions();
    const headerFooterBefore = this.parser?.headerFooterReferenceIds();
    const drawingUseBefore = this.parser?.drawingUseSnapshot(this.ast);
    const noteOrderBefore = this.parser && noteMarkOrder(this.parser);
    const unlistedBefore = this.parser && unlistedFonts(this.parser);
    // OX-06: failed op must not stay pushed — capture the base so the catch
    // path can truncate even if a future edit pushes before routing.
    const historyBase = this.history.length;
    forgetMediaFit(this.ast);
    try {
      const routeOut: unknown = this.routeOperation(op, this.engineAllowedDir);
      checkDrift({ phase: 'op', op, ast: this.ast, parser: this.parser, before: driftWas });
      this.settleRevisionRefresh();
      const warnings = [...collectRouteWarnings(routeOut), ...literalFormulaWarnings(op), ...unreachedSectionWarnings(op, this.parser)];
      // A delete of an id that is not there succeeds, as in a batch (which lists it in `skippedIds`); it is said here.
      const skipped = (routeOut as { skipped?: unknown } | null | undefined)?.skipped;
      if (Array.isArray(skipped) && skipped.length > 0) warnings.push(`nothing to delete: there is no ${skipped.join(', ')} in the document`);
      this.keepClosingParagraph();
      const sectionNote = this.reconcileSections();
      if (sectionNote) warnings.push(sectionNote);
      warnings.push(...fitAskedMedia(this.ast));
      keepPageCounts(this.ast, this.parser);
      // A page count moves or adds the end bookmark of a section. It is done now, so that a save changes nothing the model does not have.
      if (this.parser) this.parser.keepEndBookmarks(this.parser.getDocumentDom());
      syncTitleStyleFields(this.parser);
      if (noteOrderBefore) orderNotesAfter(this.parser!, noteOrderBefore);
      if (unlistedBefore) listNewFonts(this.parser!, unlistedBefore);
      this.pruneOrphanedHeaderFooters(headerFooterBefore);
      const drawingPrune = this.pruneUnusedDrawingParts(drawingUseBefore);
      if (drawingPrune?.skipped) warnings.push(`cleanupSkipped: ${drawingPrune.skipped}`);
      this.readEditedBlocks(versionsBefore, snapshot);
      this.parser?.readHeaderFooterParts(this.ast);
      const renamedIds = this.renameMovedTables();
      this.validateASTIntegrity();
      checkDrift({ phase: 'end', op, ast: this.ast, parser: this.parser, before: driftWas });
      const named = this.nameNewBlocks(blockIds(snapshot), [op]);
      this.history.push(op);
      return { warnings: warnings.map((warning) => nameInText(warning, named)), ...(renamedIds ? { renamedIds } : {}) };
    } catch (err: unknown) {
      this.owedRevisionRefresh = null;
      this.history.splice(historyBase);
      this.restoreAfterFailedBatch(snapshot, point?.packageSnapshot());
      checkDrift({ phase: 'rewound', op, ast: this.ast, parser: this.parser, before: null });
      throw err;
    }
  }

  // 4.3 Batch Execution (Track-B: sequential defaults true; quotas throw E_QUOTA)
  /**
   * Applies a list of operations as one unit. They run in the order that you list them; set `sequential: false` in the batch to run them in a fixed order that avoids
   * conflicts between operation kinds. When one fails, the document is restored to its state before the batch and the result lists each failure with a `hint` and a `remedy`.
   * Check `result.success` before you save. Throws `EngineQuotaError` when the batch is over a limit.
   *
   * @public
   */
  public async executeBatch(batch: BatchPayload): Promise<ExecutionResult> {
    return this.executeBatchSync(batch);
  }

  /**
   * `executeBatch` without the promise, for building a new document synchronously.
   *
   * @internal
   */
  public executeBatchSync(batch: BatchPayload): ExecutionResult {
    this.insertParaIds = null;
    const result: ExecutionResult = {
      success: true,
      appliedCount: 0,
      errors: [],
      rollbackTriggered: false,
      skippedIds: [],
      createdByOperation: batch.operations.map(() => []),
      warnings: [],
      revisionsPending: 0,
      possiblyStaleBodyRefs: [],
      dryRun: batch.dryRun === true,
    };

    // Track-B quotas first (fail-closed before any mutation or snapshot work).
    assertEngineQuotas(batch.operations, batch.maxSteps);
    // `table:N` is resolved against the document as it is now, so an earlier operation of this batch does not renumber what a later one names.
    const resolved: BatchPayload['operations'] = [];
    for (let i = 0; i < batch.operations.length; i++) {
      try {
        resolved.push(resolveTableSelectors(this.ast, batch.operations[i]));
      } catch (err) {
        result.success = false;
        result.errors.push({ operationIndex: i, error: (err as Error).message, hint: (err as { remedy?: string }).remedy });
        applyRevisionReport(result, this.countPendingRevisions(), undefined);
        return result;
      }
    }
    batch = { ...batch, operations: resolved };
    // Track-B: sequential defaults to TRUE — document order is preserved
    // unless the caller explicitly opts out with sequential:false.
    const sequential = batch.sequential !== false;

    // R-4: duplicate client ids rejected up-front (no mutation before gate).
    // A client-supplied `id` becomes the new node id verbatim on creator
    // ops (insert / equation-insert / chart-insert / image-insert). Accepting
    // it twice mints two live nodes sharing one id; the rerun then reports
    // createdNodeIds:[] (id already in the pre-batch set) with no warning.
    // Q1 holds ids session-scoped, so the live AST is the authority. Second
    // use fails with E_VALIDATION naming the id plus a remedy. Covers both
    // duplicate `id` within one batch and collision against live-session ids.
    // `params.id` is an accepted alias (equation/callout pick(), chart
    // resolveChartOp, plus engine dispatch normalization onto `op.id` so
    // insert/image/chart-insert honor it), so it is checked identically to
    // top-level `id`. Within-batch check stays for
    // every action (prior contract); live check applies to id-minting ops.
    const liveIdSet = new Set<string>();
    for (const section of this.ast.sections ?? []) {
      for (const n of section.nodes ?? []) {
        if (typeof n.id === 'string' && n.id) liveIdSet.add(n.id);
      }
    }
    const pendingCustomIds = new Set<string>();
    for (let i = 0; i < batch.operations.length; i++) {
      const customId = OperationEngine.requestedClientId(batch.operations[i]);
      if (!customId) continue;
      if (pendingCustomIds.has(customId)) {
        result.success = false;
        result.errors.push({
          operationIndex: i,
          error: `[E_VALIDATION] Duplicate operation id '${customId}' within the same batch.`,
          hint: `Operation ids must be unique inside one batch. Omit 'id' and each new block gets an id of its own, or supply a distinct id per operation. Re-read ids via inspect_document and retry with a fresh id for '${customId}'.`
        });
        // R-1: surface pre-batch pending revisions even on this early return
        // (no mutation happened, so this is the live remaining count).
        applyRevisionReport(result, this.countPendingRevisions(), undefined);
        return result;
      }
      if (OperationEngine.mintsNodeId(batch.operations[i]) && liveIdSet.has(customId)) {
        result.success = false;
        result.errors.push({
          operationIndex: i,
          error: `[E_VALIDATION] Operation id '${customId}' collides with a live node id in this session.`,
          hint: `An id you choose lasts for the session and must be unique among live nodes. Omit 'id' to get an id that is kept in the file, or re-read ids via inspect_document and retry with a fresh id distinct from '${customId}'.`
        });
        applyRevisionReport(result, this.countPendingRevisions(), undefined);
        return result;
      }
      pendingCustomIds.add(customId);
      liveIdSet.add(customId);
    }

    // Equations that cannot be converted are named together, so that one retry can mend them all.
    const unconvertible = this.unconvertibleEquations(batch.operations);
    if (unconvertible.length > 1) {
      result.success = false;
      const all = unconvertible.map((u) => `operation ${u.index}: ${u.problem}`).join(' | ');
      result.errors.push({ operationIndex: unconvertible[0].index, error: `[E_VALIDATION] ${unconvertible.length} equations cannot be converted. ${all}` });
      for (const u of unconvertible.slice(1)) result.errors.push({ operationIndex: u.index, error: `[E_VALIDATION] ${u.problem}` });
      applyRevisionReport(result, this.countPendingRevisions(), undefined);
      return result;
    }

    // Sort operations safely (stage 4.3) unless sequential (the default).
    // NOTE: `?? 99` (not `|| 99`) — rank 0 (metadata) is valid and must be
    // preserved; `||` would coerce 0 to 99 and run metadata last.
    // The index each operation has in the caller's list, in the order they run (a stable sort keeps the caller's order within one kind).
    const runOrder = batch.operations.map((_, index) => index);
    if (!sequential) {
      runOrder.sort((a, b) => (this.sortOrder[this.resolveAction(batch.operations[a])] ?? 99) - (this.sortOrder[this.resolveAction(batch.operations[b])] ?? 99));
    }
    // Copies: running an operation writes into it (`end` becomes an id), and the caller's list has to run a second time as it was written.
    const sortedOps = runOrder.map((index) => {
      const op = batch.operations[index] as BaseOperation & { params?: unknown };
      return { ...op, ...(typeof op.params === 'object' && op.params !== null ? { params: { ...op.params } } : {}) } as BaseOperation;
    });

    // 4.4 Atomic Rollback: copy the AST, and every zip entry so a failed batch can be rewound byte-for-byte, not just
    // at the AST level. One copy of the body tree serves both; document.xml is written from it only when it is needed.
    const point = this.parser?.captureRollbackPoint();
    const snapshot = cloneAST(this.ast, point?.copyOf);
    const driftAtStart: DriftBefore | null = driftBefore(this.ast);
    const versionsBefore = this.blockVersions();
    const headerFooterBefore = this.parser?.headerFooterReferenceIds();
    const drawingUseBefore = this.parser?.drawingUseSnapshot(this.ast);
    const brokenBefore = new Set(this.parser ? brokenReferences(elementsNamed(this.parser.getDocumentDom(), 'w:body')[0]).map(({ field }) => field.begin) : []);
    const numbersBefore = this.parser && fieldValues(elementsNamed(this.parser.getDocumentDom(), 'w:body')[0], this.numberingContext());
    const noteOrderBefore = this.parser && noteMarkOrder(this.parser);
    const unlistedBefore = this.parser && unlistedFonts(this.parser);
    // OX-06: rewind history[] on rollback — ops pushed before the failure
    // must not survive the rewind (they describe DOM state that no longer
    // exists). Manager snapshot/redo stacks need no engine-side pop: the
    // engine never pushes them (only document-manager.commitTransaction does,
    // and the IPC layer in electron/main.ts calls it strictly AFTER a
    // successful batch). Restoring the package keeps any pre-batch manager
    // snapshot valid against the live DOM by construction.
    const historyBase = this.history.length;
    // Dry-run before-image: captured after the quota/id gates (no mutation
    // happened yet) so the preview diffs exactly what this batch would do.
    const dryRun = batch.dryRun === true;
    const dryRunBefore = dryRun ? snapshotNodeText(this.ast) : null;
    const dryRunPartBefore = dryRun && this.parser && sortedOps.some(replacesInDocument)
      ? snapshotPartParagraphTexts(this.parser)
      : null;
    const dryRunTouched = dryRun ? collectBatchTouchedIds(sortedOps, this.ast) : null;
    // B-1: faults the document already has do not refuse this batch; only faults it adds do.
    const structuralBaseline = this.structuralBaselineFor(sortedOps);
    this.owedRevisionRefresh = null;
    forgetMediaFit(this.ast);

    // With sequential: false every operation runs and every failure is reported; the batch is then rolled back as a whole (below the loop).
    let firstFailure: { code: NonNullable<ReturnType<typeof getEngineErrorCode>>; message: string; remedy: string } | null = null;
    // Set while a dry run has built the file for its preview: calling it takes back what that build marked as stored.
    let putStoredBack: (() => void) | undefined;
    try {
      let guidedHeadings = false;
      let expandedSteps = 0;
      // The notes of the steps that draw a cover (the text colour a dark band got) describe the design, not a choice of the caller's.
      const coverSteps = new Set<BaseOperation>();
      const knownIds = new Set(this.ast.sections.flatMap((section) => section.nodes.map((node) => node.id)));
      const seen = new Map(versionsBefore);
      for (let i = 0; i < sortedOps.length; i++) {
        const op = sortedOps[i];
        // The index the caller gave the operation: sequential: false runs them in another order.
        const callerIndex = runOrder[i];
        try {
          // 4.1 Layer 8 Validation
          this.validateOperation(op);
          // A cover page is drawn by the public operations of the template's cover: they take its place in the list, and an error in one of them is
          // reported at the cover page's own index.
          if (this.resolveAction(op) === 'coverPage') {
            const tracked = trackingRequested(op, this.ast.settings.trackChanges);
            const steps = coverPageOperations(op as CoverPageOperation, this.ast, this.parser, this.activeGuide)
              // Only what is inserted is tracked (also when the document tracks every edit): the look, the page and the words of that new content belong to it, and rejecting the insertion takes them away with it.
              .map((step) => ({ ...step, trackChanges: step.action === 'insert' ? tracked : false }) as unknown as BaseOperation);
            for (const step of steps) coverSteps.add(step);
            sortedOps.splice(i, 1, ...steps);
            runOrder.splice(i, 1, ...steps.map(() => callerIndex));
            expandedSteps += steps.length - 1;
            i--;
            continue;
          }
          // A heading of level 1 or 2 takes the guide's colour, weight and font: written once into the document's heading styles.
          if (this.activeGuide && this.guideHeadingStyles && !guidedHeadings && mentionsGuidedHeading(op)) {
            guidedHeadings = true;
            const restyled = applyGuideHeadingStyles(this.parser?.getStylesDom(), this.activeGuide);
            // The result says which styles the guide changed, so a person knows what else of the document is still its own.
            if (restyled.length > 0) result.warnings.push(`The guide changed these styles of the document: ${restyled.join(', ')}. Every other style stays as the file has it.`);
          }
          // Anchor 'start'/'end' resolves here — execution time, after prior
          // ops in this batch applied (order-sensitive by design).
          this.resolveAnchorAlias(op);
          let movedBreak = false;
          keepInAnchorSection(this.ast, op, (holder) => {
            movedBreak = true;
            stampMissingParaIds(holder, holder.ownerDocument as Document, `${op.anchor as string}:break`);
            const id = holder.getAttribute('w14:paraId') as string;
            this.parser?.nodeMap.set(id, holder);
            return id;
          });

          this.checkExpectedVersion(op);
          // Route operation
          const driftWas = driftBefore(this.ast, i);
          const routeOut: unknown = this.routeOperation(op, batch.allowedDir ?? this.engineAllowedDir);
          for (const w of coverSteps.has(op) ? [] : [...collectRouteWarnings(routeOut), ...literalFormulaWarnings(op), ...unreachedSectionWarnings(op, this.parser)]) {
            if (!result.warnings.includes(w)) result.warnings.push(w);
          }
          if (op.action === 'trackedChange' && routeOut && typeof routeOut === 'object' && 'resolved' in routeOut) {
            const nextRes = routeOut as RevisionResolution;
            if (!result.revisionResolution) {
              result.revisionResolution = {
                resolved: nextRes.resolved,
                resolvedIds: [...nextRes.resolvedIds],
                byKind: { ...nextRes.byKind },
                unresolved: [...nextRes.unresolved],
                ...(nextRes.removedNodeIds ? { removedNodeIds: [...nextRes.removedNodeIds] } : {}),
                ...(nextRes.idsMayHaveChanged ? { idsMayHaveChanged: true } : {}),
                ...(nextRes.removedBookmarks ? { removedBookmarks: [...nextRes.removedBookmarks] } : {}),
                ...(nextRes.removedComments ? { removedComments: [...nextRes.removedComments] } : {}),
                ...(nextRes.staleLinks ? { staleLinks: nextRes.staleLinks.map(link => ({ ...link })) } : {}),
              };
            } else {
              const cur = result.revisionResolution;
              cur.resolved += nextRes.resolved;
              for (const id of nextRes.resolvedIds) {
                if (!cur.resolvedIds.includes(id)) cur.resolvedIds.push(id);
              }
              for (const [k, v] of Object.entries(nextRes.byKind)) {
                cur.byKind[k] = (cur.byKind[k] ?? 0) + v;
              }
              for (const item of nextRes.unresolved) {
                // The same stuck revision reported by two operations is one revision, not two.
                const same = cur.unresolved.find(o => o.kind === item.kind && o.part === item.part && o.nodeId === item.nodeId && o.reason === item.reason);
                if (same) same.count = Math.max(same.count, item.count); else cur.unresolved.push({ ...item });
              }
              if (nextRes.removedNodeIds) {
                cur.removedNodeIds ??= [];
                for (const nid of nextRes.removedNodeIds) {
                  if (!cur.removedNodeIds.includes(nid)) cur.removedNodeIds.push(nid);
                }
              }
              if (nextRes.idsMayHaveChanged) cur.idsMayHaveChanged = true;
              if (nextRes.removedBookmarks) cur.removedBookmarks = [...new Set([...(cur.removedBookmarks ?? []), ...nextRes.removedBookmarks])];
              if (nextRes.removedComments) cur.removedComments = [...new Set([...(cur.removedComments ?? []), ...nextRes.removedComments])];
              if (nextRes.staleLinks) cur.staleLinks = [...(cur.staleLinks ?? []), ...nextRes.staleLinks.map(link => ({ ...link }))];
            }
          }
          const entry = trackingEntryOf(op);
          const key = trackingKeyOf(op);
          const unfinished = NOT_RECORDED_YET[key];
          if ((entry?.cls === 'notTrackable' || unfinished) && trackingRequested(op, this.ast.settings.trackChanges)) {
            (result.notTracked ??= []).push({ operationIndex: i, action: key || op.action, reason: entry?.cls === 'notTrackable' ? entry.reason! : unfinished });
          }
          if (routeOut && typeof routeOut === 'object' && typeof (routeOut as { notTracked?: unknown }).notTracked === 'string') {
            (result.notTracked ??= []).push({ operationIndex: i, action: key, reason: (routeOut as { notTracked: string }).notTracked });
          }
          if (routeOut && typeof routeOut === 'object' && 'revisionIds' in routeOut &&
              Array.isArray((routeOut as { revisionIds?: unknown }).revisionIds)) {
            result.revisionIds ??= [];
            result.revisionIds.push(...(routeOut as { revisionIds: number[] }).revisionIds);
          }
          // OX-04: surface delete skips at the batch level too (deduped —
          // same ghost twice reports once, across ops as well as within).
          const skippedRaw: unknown = (routeOut as Record<string, unknown> | null | undefined)?.['skipped'];
          const skipped: string[] = Array.isArray(skippedRaw)
            ? (skippedRaw as unknown[]).filter((v: unknown): v is string => typeof v === 'string')
            : [];
          if (skipped.length > 0) {
            for (const id of skipped) {
              if (!result.skippedIds.includes(id)) result.skippedIds.push(id);
            }
          }
          const chartUpdate = (routeOut as { chartUpdate?: ChartUpdateReport } | null | undefined)?.chartUpdate;
          if (chartUpdate && typeof chartUpdate === 'object') (result.chartUpdates ??= []).push(chartUpdate);
          // R-14: carry chart stale-refs (advisory, additive, deduped by nodeId).
          for (const r of collectStaleBodyRefs(routeOut)) {
            if (!result.possiblyStaleBodyRefs.some((e) => e.nodeId === r.nodeId)) result.possiblyStaleBodyRefs.push(r);
          }
          // D2: appliedCount counts only applied work. An all-miss delete
          // (deleted 0, skipped >0) is idempotent success with zero applies.
          const deletedRaw: unknown = (routeOut as Record<string, unknown> | null | undefined)?.['deleted'];
          const deleted: unknown[] | null = Array.isArray(deletedRaw) ? (deletedRaw as unknown[]) : null;
          const isAllMissDelete =
            deleted !== null && deleted.length === 0 && skipped.length > 0;
          if (!isAllMissDelete) {
            result.appliedCount++;
          }
          this.history.push(op);
          // The next operation sees the sections, page settings and block facts that this one left.
          const more = i < sortedOps.length - 1;
          if (more) {
            // Listing the sections walks the body, so it is done only after an operation that can change them.
            const type = (op as { type?: unknown }).type;
            const keepsSections = !movedBreak && (WITHIN_BLOCK_ACTIONS.has(op.action) || (op.action === 'insert' && BLOCK_INSERT_TYPES.has(String(type))));
            const sectionNote = keepsSections ? null : this.reconcileSections();
            if (sectionNote && !result.warnings.includes(sectionNote)) result.warnings.push(sectionNote);
          }
          this.afterOperation(seen, knownIds, result.createdByOperation[callerIndex] as string[], more);
          if (more) checkDrift({ phase: 'op', op, ast: this.ast, parser: this.parser, before: driftWas });
          batch.onProgress?.(result.appliedCount, sortedOps.length, 'processing');
        } catch (err: unknown) {
          const msg = err instanceof Error ? err.message : String(err);
          const stack = errorText(err, msg);
          result.success = false;
          // 4.2 Self-Correction Hint Generation
          const hint = this.generateHint(op, msg);
          // Authored remedies ride on the op error (e.g. chart refusals); keep
          // them on the recorded failure so consumers do not have to parse the
          // rollback envelope or fall back to a generic hint.
          const rawRemedy = (err as { remedy?: unknown } | null | undefined)?.remedy;
          const propRemedy =
            typeof rawRemedy === 'string' && rawRemedy.trim() !== '' ? rawRemedy : undefined;
          // The remedy and the hint keep naming MCP tools (agents act on those names). When they do,
          // `libraryRemedy` gives the same text with the library equivalent next to each tool.
          const library = libraryRemedy(propRemedy ?? hint);
          result.errors.push({
            operationIndex: callerIndex,
            error: stack,
            hint,
            ...(propRemedy !== undefined ? { remedy: propRemedy } : {}),
            ...(library !== undefined ? { libraryRemedy: library } : {}),
          });

          const failureRemedy = propRemedy ?? hint ?? msg.split('Remedy:')[1]?.trim() ?? 're-inspect ids via inspect_document and retry with a valid node id';
          firstFailure ??= { code: getEngineErrorCode(err) ?? 'E_VALIDATION', message: `Batch operation ${callerIndex} failed: ${msg}`, remedy: failureRemedy };
          if (sequential) {
            // Single envelope: the thrown error keeps the op failure's
            // machine code and remedy (thrown batch errors used to drop
            // both, forcing message-parsing for HTTP mapping). The batch's
            // self-correction hint rides as the remedy fallback when the op
            // error carried none of its own.
            throw toError(firstFailure.code, firstFailure.message, firstFailure.remedy);
          }
        }
      }
      // sequential: false ran every operation; one or more failed, so nothing of the batch is kept.
      if (firstFailure) throw toError(firstFailure.code, firstFailure.message, firstFailure.remedy);

      this.settleRevisionRefresh();
      // Numbers and what cites them follow the edit; before the checks, so they check what will be saved.
      if (numbersBefore) this.followNumbers(numbersBefore, brokenBefore, sortedOps);
      // A cover page counts once, however many operations draw it, and its title is the title of the document when the file had none of its own.
      if (expandedSteps > 0) {
        result.appliedCount = Math.max(0, result.appliedCount - expandedSteps);
        applyDocumentIdentity(this.ast, this.parser);
      }
      // Post-Batch structural validation
      // B-1 validate-on-batch gate: when a batch touches table/chart/drawing
      // content, run a cheap O(N) structural check BEFORE commit so
      // success=true + invalid bytes becomes impossible (loud error here
      // flows into the catch below: rollback + success=false). Full XSD
      // (@attentionform/ooxml-validator via worker, ~4ms/doc dominating a ~150ms
      // rezip per the stage-B measurement ledger) is deliberately NOT run
      // per batch — it would double batch cost for interactive paths.
      if (this.batchTouchesStructuredContent(sortedOps)) {
        this.assertStructuredContentValid(structuralBaseline);
      }
      // Operations that add, delete or move a section break paragraph change
      // where the file's sections end: bring the model's sections in line.
      this.keepClosingParagraph();
      const sectionNote = this.reconcileSections();
      if (sectionNote && !result.warnings.includes(sectionNote)) result.warnings.push(sectionNote);
      // Pictures and charts that were sized for a wider text area are made to fit the columns and page they end in.
      result.warnings.push(...fitAskedMedia(this.ast));
      syncTitleStyleFields(this.parser);
      keepPageCounts(this.ast, this.parser);
      // A page count moves or adds the end bookmark of a section. It is done now, so that a save changes nothing the model does not have.
      if (this.parser) this.parser.keepEndBookmarks(this.parser.getDocumentDom());
      if (noteOrderBefore) orderNotesAfter(this.parser!, noteOrderBefore);
      if (unlistedBefore) listNewFonts(this.parser!, unlistedBefore);
      this.pruneOrphanedHeaderFooters(headerFooterBefore);
      const drawingPrune = this.pruneUnusedDrawingParts(drawingUseBefore);
      if (drawingPrune) {
        if (drawingPrune.parts.length > 0) result.prunedParts = drawingPrune.parts;
        if (drawingPrune.skipped) result.cleanupSkipped = drawingPrune.skipped;
        if (drawingPrune.existingDefects.length > 0 && (drawingPrune.parts.length > 0 || drawingPrune.skipped)) {
          result.existingDefects = drawingPrune.existingDefects;
        }
      }
      this.readEditedBlocks(versionsBefore, snapshot);
      this.parser?.readHeaderFooterParts(this.ast);
      const renamed = this.renameMovedTables();
      if (renamed) {
        result.renamedIds = renamed;
        for (const made of result.createdByOperation) made.splice(0, made.length, ...made.map((id) => renamed[id] ?? id));
      }
      this.validateASTIntegrity();
      this.keepLive(result.createdByOperation);
      checkDrift({ phase: 'end', op: sortedOps.length === 1 ? sortedOps[0] : { action: 'batch' }, ast: this.ast, parser: this.parser, before: driftAtStart });
      if (!batch.keepIds) {
        nameInResult(result, this.nameNewBlocks(blockIds(snapshot), batch.operations));
      }
      batch.onProgress?.(result.appliedCount, sortedOps.length, 'completed');
      // R-1: remaining w:ins + w:del in the doc (batch-created + pre-existing).
      applyRevisionReport(result, this.countPendingRevisions(), result.revisionResolution);
      if (dryRun) {
        // Preview mode: the attempt above is the validation. Capture the
        // post-batch package for out-of-band checks, publish the preview,
        // then rewind package + AST + history so nothing persists.
        // restoreAfterFailedBatch is reused as the rewind primitive (its
        // contract is "restore pre-batch state", independent of why).
        putStoredBack = this.parser?.holdStoredState();
        if (this.parser) {
          try {
            result.dryRunBytes = this.parser.rezip();
          } catch {
            /* preview still served without out-of-band bytes */
          }
        }
        result.preview = buildDryRunPreview(dryRunBefore as Map<string, string>, dryRunTouched as string[], this.ast, dryRunPartBefore, this.parser);
        this.restoreAfterFailedBatch(snapshot, point?.packageSnapshot());
        checkDrift({ phase: 'rewound', op: { action: 'dryRun' }, ast: this.ast, parser: this.parser, before: null });
        putStoredBack?.();
        this.history.splice(historyBase);
        for (const made of result.createdByOperation) made.length = 0;
        delete result.renamedIds;
        applyRevisionReport(result, this.countPendingRevisions(), result.revisionResolution);
      }

    } catch (criticalErr: unknown) {
      this.owedRevisionRefresh = null;
      const criticalMsg = criticalErr instanceof Error ? criticalErr.message : String(criticalErr);
      // Typed ExecutionResult (errors + rollbackTriggered + onProgress 'error')
      // is the channel; CLI remains the logging surface. Full diagnostic text
      // (stack, rollback sentence, legacy-path detail) rides errors[] — same
      // text as the removed console.error/warns, behavior otherwise identical.
      const criticalStack = errorText(criticalErr, criticalMsg);
      // 4.4 Atomic Rollback
      const legacyDetail = this.restoreAfterFailedBatch(snapshot, point?.packageSnapshot());
      checkDrift({ phase: 'rewound', op: { action: 'failed' }, ast: this.ast, parser: this.parser, before: null });
      // A dry run that failed after its build also leaves what counts as stored as it was.
      putStoredBack?.();
      // OX-06: truncate ops pushed before the failure so history[] describes
      // the rewound DOM, not the discarded attempt.
      this.history.splice(historyBase);
      result.rollbackTriggered = true;
      result.success = false;
      // D2: skippedIds describe the rewound attempt, not live state — clear
      // so callers cannot mistake rolled-back skips for live outcome.
      result.skippedIds = [];
      result.createdByOperation = batch.operations.map(() => []);
      delete result.renamedIds;
      result.warnings = [];
      result.possiblyStaleBodyRefs = [];
      // R-1: rewound state — report what remains after rollback, not the attempt.
      applyRevisionReport(result, this.countPendingRevisions(), undefined);
      // Pass the critical error into the result with the full diagnostic text:
      // stack (was message-only), the rollback sentence (was a console.warn),
      // and the no-parser legacy detail when that path was taken.
      const rollbackNote = 'Rollback triggered. AST restored to previous snapshot.';
      const criticalParts = legacyDetail
        ? [criticalStack, rollbackNote, legacyDetail]
        : [criticalStack, rollbackNote];
      result.errors.push({ operationIndex: -1, error: criticalParts.join(' '), hint: "Rollback triggered due to batch failure." });
      batch.onProgress?.(result.appliedCount, sortedOps.length, 'error');
    }

    return result;
  }

  /**
   * Counts the tracked changes (insertions and deletions) that are still pending in the document. It reads the parser's document when there is one,
   * and the AST otherwise. It never throws and changes nothing.
   *
   * @public
   */
  public countPendingRevisions(): number {
    try {
      const dom = this.parser?.getDocumentDom?.() ?? this.parser?.getDom?.();
      if (dom && typeof (dom as Document).getElementsByTagName === 'function') {
        return this.parser?.countPackageRevisions() ?? 0;
      }
    } catch {
      /* fall through to AST scan */
    }
    let n = 0;
    try {
      for (const section of this.ast.sections ?? []) {
        for (const node of section.nodes ?? []) {
          const xml = (node as { xml?: unknown }).xml as
            | { getElementsByTagName?: (tag: string) => { length: number } }
            | undefined;
          if (!xml || typeof xml.getElementsByTagName !== 'function') continue;
          n += xml.getElementsByTagName('w:ins').length + xml.getElementsByTagName('w:del').length;
        }
      }
    } catch {
      /* best-effort: return what was counted */
    }
    return n;
  }

  /**
   * Rewinds state after a failed batch. With a parser attached, the whole OOXML
   * package is restored from the pre-batch snapshot and THIS ast object is
   * rebuilt IN PLACE (sections spliced, maps re-keyed) so external references
   * to the AST remain valid. The blocks and sections get back the ids and
   * versions they had before the batch, so ids handed out earlier still
   * resolve (see refreshAstInPlace). Without a parser, falls back to the
   * legacy cloned-AST rollback (documented best-effort).
   * Returns a diagnostic for batch callers to carry in typed errors[]: on the
   * parser path, what could not be kept (null when nothing was lost); on the
   * legacy path, the same text as the removed console.warn.
   */
  private restoreAfterFailedBatch(snapshot: DocumentAST, pkgSnap?: Map<string, Buffer>): string | null {
    this.insertParaIds = null;
    if (this.parser && pkgSnap) {
      this.parser.restorePackageSnapshot(pkgSnap);
      // Also re-points the parser's bare-rezip numbering cache at this.ast
      // (D1R2-3): without it, numbering defs minted after a rollback would be
      // invisible to bare rezip().
      const notes = refreshAstInPlace(this.ast, this.parser, { carryIdentityFrom: snapshot });
      return notes.length > 0 ? notes.join(' ') : null;
    } else {
      // No parser attached: legacy AST-only rollback (best-effort — the live
      // document DOM cannot be rewound without a parser). The typed
      // ExecutionResult (rollbackTriggered + errors) is the channel; the
      // returned string carries the dropped warn text (same text preserved).
      this.rollback(snapshot);
      return 'OperationEngine: no parser attached — using legacy AST-only rollback; the live document DOM cannot be rewound.';
    }
  }

  private blockVersions(): Map<DocumentNode, number> {
    return new Map(this.ast.sections.flatMap((section) => section.nodes.map((node) => [node, node.version] as const)));
  }

  /** Gives each table whose first cell changed the id a reopened file gives it, in the model too. Undefined when none did. */
  private renameMovedTables(): Record<string, string> | undefined {
    const renamed = this.parser?.renameMovedTables() ?? {};
    if (Object.keys(renamed).length === 0) return undefined;
    for (const section of this.ast.sections) {
      for (const node of section.nodes) {
        const to = renamed[node.id];
        if (to !== undefined && this.parser!.nodeMap.get(to) === node.xml) node.id = to;
      }
    }
    return renamed;
  }

  /**
   * After an operation of a batch: notes the blocks it made and, when another operation follows, reads again those it made or gave a new
   * version. One walk over the blocks, since this runs for every operation. `seen` holds the version each block had when it was last read.
   */
  private afterOperation(seen: Map<DocumentNode, number>, known: Set<string>, made: string[], more: boolean): void {
    const changed: DocumentNode[] = [];
    for (const section of this.ast.sections) {
      for (const node of section.nodes) {
        if (seen.get(node) === node.version) continue;
        if (!known.has(node.id)) {
          known.add(node.id);
          made.push(node.id);
        }
        if (!more || !node.xml) continue;
        seen.set(node, node.version);
        checksumOnRead(node);
        changed.push(node);
      }
    }
    if (more) this.parser?.readAgain(changed, this.ast);
  }

  /**
   * `expectedVersion` guards the block that an operation names, whatever the operation does with it: the target, or the anchor when the
   * target names no block. A cell address names its table. A header, footer or note paragraph carries no version and is not checked here.
   */
  private checkExpectedVersion(op: BaseOperation): void {
    const fields = op as BaseOperation & { expectedVersion?: number; anchor?: unknown; params?: { expectedVersion?: number; target?: unknown; anchor?: unknown } };
    const expected = fields.expectedVersion ?? fields.params?.expectedVersion;
    if (expected === undefined) return;
    if (replacesInDocument(op)) {
      throw new EngineValidationError("expectedVersion guards a block, and target 'document' names none.", 'leave expectedVersion out, or target the block.');
    }
    for (const named of [fields.target ?? fields.params?.target, fields.anchor ?? fields.params?.anchor]) {
      const ids = (Array.isArray(named) ? named : [named]).map((ref) => parseCellAddress(ref)?.tableId ?? ref);
      const nodes = this.ast.sections.flatMap((section) => section.nodes).filter((node) => ids.includes(node.id));
      for (const node of nodes) validateVersion(node, expected);
      if (nodes.length > 0) return;
      if (this.namesPartParagraph(ids)) {
        throw new EngineValidationError('A header, footer or note paragraph carries no version, so expectedVersion cannot guard it.', 'leave expectedVersion out.');
      }
    }
  }

  private namesPartParagraph(ids: unknown[]): boolean {
    if (!this.parser) return false;
    const parts = [...this.parser.getHeaderFooterParagraphIds(), ...this.parser.getNoteParagraphIds()];
    return ids.some((id) => typeof id === 'string' && (/^(header|footer):/.test(id) || parts.some((part) => part.ids.includes(id))));
  }

  /**
   * The type and facts of every block that the call added or changed, read from the document as a reader of the saved file reads them.
   * An operation does not work them out itself. A block whose XML changed without a new version gets one. Other blocks are not read again.
   */
  private readEditedBlocks(before: Map<DocumentNode, number>, copies: DocumentAST): void {
    const was = new Map(copies.sections.flatMap((section) => section.nodes.map((node) => [node.id, node.xml as Element] as const)));
    const changed: DocumentNode[] = [];
    for (const section of this.ast.sections) {
      for (const node of section.nodes) {
        // A block an operation made carries the hash it had then.
        checksumOnRead(node);
        const element = node.xml as Element | undefined;
        if (!element) continue;
        if (before.get(node) === node.version) {
          const earlier = was.get(node.id);
          if (!earlier || sameXml(earlier, element)) continue;
          // Changed on the way, by a bookmark or a section break moved onto it: a version handed out before no longer holds.
          node.version += 1;
        }
        changed.push(node);
      }
    }
    if (this.parser) return this.parser.readAgain(changed, this.ast);
    for (const node of changed) {
      const element = node.xml as Element;
      const xml = new XMLSerializer().serializeToString(element);
      Object.assign(node.metadata, blockFacts(element, xml));
      node.type = blockType(element, xml, node.type);
    }
  }

  /**
   * A save adds a paragraph after a table that ends the body when a page count needs one. It is added here, to the document and to the
   * block list together: a list without it has one block too few, and a rollback that reads the file again then loses ids and versions.
   */
  private keepClosingParagraph(): void {
    if (!this.parser) return;
    const dom = this.parser.getDocumentDom();
    this.parser.keepEndBookmarks(dom);
    const body = elementsNamed(dom, 'w:body')[0];
    let last = body?.lastChild as Element | null | undefined;
    while (last && (last.nodeType !== 1 || last.tagName === 'w:sectPr')) last = last.previousSibling as Element | null;
    const section = this.ast.sections[this.ast.sections.length - 1];
    // A paragraph read from the file carries its session id; one an operation made may not, so every section is asked too: the paragraph
    // that ends the body can be the break of an earlier section, with no blocks after it.
    if (!section || !last || last.tagName !== 'w:p' || last.getAttribute('data-astra-id') || this.ast.sections.some((s) => s.nodes.some((node) => node.xml === last))) return;
    stampMissingParaIds(last, dom, 'closing-paragraph');
    const id = last.getAttribute('w14:paraId')!;
    last.setAttribute('data-astra-id', id);
    this.parser.nodeMap.set(id, last);
    section.nodes.push({
      id,
      type: 'paragraph',
      xml: last,
      metadata: { text: '', hasCitation: false, hasComment: false, hasBookmark: true, hasTrackedChanges: false, hasEquation: false, hasField: false, hasImage: false, hasHyperlink: false },
      version: 1,
      checksum: calculateNodeChecksumSync(new XMLSerializer().serializeToString(last)),
    });
  }

  /** Drops the ids of blocks that a later operation took away again. */
  /**
   * A block made since `before` was taken gets the id that the saved file gives it, so the id still works after
   * reopening. An id that one of `operations` chose stays. Returns the old and new id of each block renamed.
   *
   * @internal
   */
  public nameNewBlocks(before: Set<string>, operations: ReadonlyArray<object>): Record<string, string> {
    if (!this.parser) return {};
    const chosen = new Set(operations.map((op) => (op as { id?: unknown }).id));
    const made = this.ast.sections.flatMap((section) => section.nodes).filter((node) => !before.has(node.id) && !chosen.has(node.id));
    return this.parser.nameCreatedBlocks(made);
  }

  private keepLive(byOperation: string[][]): void {
    const live = new Set(this.ast.sections.flatMap((section) => section.nodes.map((node) => node.id)));
    for (const made of byOperation) made.splice(0, made.length, ...made.filter((id) => live.has(id)));
  }

  /**
   * Keeps the model's sections in step with the section breaks in the
   * document after operations ran. Returns a sentence when it had to rebuild
   * them. Needs a parser: its document is what the file will contain.
   */
  private reconcileSections(): string | null {
    if (!this.parser) return null;
    // Found among the children of the root: a search by tag name walks the whole document, and this runs between operations.
    const body = (Array.from(this.parser.getDocumentDom().documentElement.childNodes).find((node) => node.nodeName === 'w:body') ?? null) as Element | null;
    const note = reconcileSections(this.ast.sections, body);
    const lacksId = this.ast.sections.slice(0, -1).some((section) => {
      const opener = section.nodes.at(-1)?.xml as Element | undefined;
      return !!opener && !opener.getAttribute('w14:paraId');
    });
    // A break an operation just added has no paragraph id until the save: it gets the same one now.
    if (lacksId) stampWordIds(this.parser.getDocumentDom());
    nameSections(this.ast.sections);
    return note;
  }

  /**
   * Removes header and footer parts the operations left without a reference
   * (a deleted section break), so their text does not stay in the saved file.
   * Best effort: when anything looks unsafe nothing is removed.
   */
  private pruneOrphanedHeaderFooters(before: ReadonlySet<string> | undefined): void {
    if (!this.parser || !before || before.size === 0) return;
    this.parser.pruneOrphanedHeaderFooters(this.ast, before);
  }

  /**
   * Removes chart and image parts the operations left unreachable (a deleted chart: part, workbook, style
   * parts, relationship; a deleted picture: its file). Runs only when the document had drawings before the
   * edit. A failure to apply that cannot be restored throws, and the batch rolls back.
   */
  private pruneUnusedDrawingParts(before: DrawingUseBefore | undefined) {
    if (!this.parser) return undefined;
    // No drawings before the edit: every drawing relationship now was created by it (insert, then delete).
    return this.parser.pruneUnusedDrawingParts(this.ast, before ?? { relationships: new Map(), referenced: new Set() });
  }

  private validateASTIntegrity() {
    // We don't import DOMParser globally to avoid circular deps, just use the xml node's ownerDocument
    for (const section of this.ast.sections) {
      for (const node of section.nodes) {
        if (!node.xml) {
          throw structuralRefusal(
            `AST corruption: Node ${node.id} lost its XML reference.`,
            're-read the document via inspect_document and retry the batch'
          );
        }
        // If it's a real DOM element (has cloneNode), ensure it still has a tagName
        if (typeof node.xml.cloneNode === 'function' && !node.xml.tagName) {
          throw structuralRefusal(
            `AST corruption: Node ${node.id} lost its XML reference.`,
            're-read the document via inspect_document and retry the batch'
          );
        }
      }
    }
  }

  /**
   * B-1: true when any op in the batch can reshape table/chart/drawing XML
   * (direct table/chart/image ops, or inserts carrying those payloads —
   * including raw 'xml', which may embed w:tbl/w:drawing verbatim).
   */
  private batchTouchesStructuredContent(ops: BaseOperation[]): boolean {
    return ops.some(op => {
      const action = this.resolveAction(op);
      if (action === 'table' || action === 'chart' || action === 'image') return true;
      if (action === 'insert') {
        const fields = op as unknown as Record<string, unknown>;
        const t = String(fields['type'] ?? fields['insertType'] ?? '');
        if (t === 'table' || t === 'chart' || t === 'image' || t === 'xml') return true;
      }
      return false;
    });
  }

  /**
   * B-1 validate-on-batch gate (cheap O(N) DOM scan, no XSD, no rezip).
   * Throws loudly on the first structural violation the batch ADDED so the
   * batch catch block rolls back instead of reporting success=true over
   * invalid bytes. A violation that was already in the document before the
   * batch (`baseline`, the same element with the same kind of fault) is not the
   * batch's doing and does not refuse it: a document with one broken table
   * still takes an edit to a good table, while an edit that breaks a table,
   * or adds a new broken one, is still refused. The checks:
   * - every w:tbl has >= 1 w:tr, every w:tr has >= 1 w:tc, every w:tc has
   *   >= 1 w:p (direct children only — nested tables must not satisfy the
   *   outer cell), and gridSpan values stay >= 1;
   * - every w:drawing carries wp:inline|wp:anchor with wp:extent + wp:docPr
   *   + a:graphic (a drawing without extent/docPr fails Word validation);
   * - every c:chart reference carries its r:id (unresolvable chart refs fail
   *   validation at save).
   */
  private assertStructuredContentValid(baseline: StructuralBaseline | null = null): void {
    for (const v of this.findStructuralViolations()) {
      if (baseline?.get(v.element)?.has(v.kind)) continue;
      throw structuralRefusal(v.message, v.remedy);
    }
  }

  /** The structural faults in the document now, in document order, one entry per fault. */
  private findStructuralViolations(): StructuralViolation[] {
    const found: StructuralViolation[] = [];
    const direct = (parent: Element, tag: string): Element[] => {
      const out: Element[] = [];
      const kids = parent.childNodes;
      for (let i = 0; i < kids.length; i++) {
        const k = kids[i] as Element;
        if ((k as unknown as { nodeType?: number }).nodeType === 1 && (k as Element).tagName === tag) out.push(k as Element);
      }
      return out;
    };
    for (const section of this.ast.sections) {
      for (const node of section.nodes) {
        const xml = node.xml as Element | undefined;
        if (!xml || typeof (xml as Element).getElementsByTagName !== 'function') continue;
        const el = xml as Element;
        const tables = el.tagName === 'w:tbl' ? [el] : Array.from(el.getElementsByTagName('w:tbl')) as Element[];
        for (const tbl of tables) {
          const rows = tableRows(tbl);
          if (rows.length === 0) {
            found.push({
              element: tbl,
              kind: 'table-no-rows',
              message: `[B-1 structural gate] Table node '${node.id}' has no w:tr rows — refusing to commit an invalid table. Remedy: delete the empty table or add a row, then retry.`,
              remedy: 'delete the empty table or add a row, then retry',
            });
            continue;
          }
          for (const tr of rows) {
            const cells = rowCells(tr);
            if (cells.length === 0) {
              found.push({
                element: tr,
                kind: 'row-no-cells',
                message: `[B-1 structural gate] Table node '${node.id}' has a w:tr with no w:tc cells — refusing to commit an invalid table. Remedy: re-read via inspect_document and repair the row, then retry.`,
                remedy: 're-read via inspect_document and repair the row, then retry',
              });
              continue;
            }
            for (const tc of cells) {
              if (direct(tc, 'w:p').length === 0) {
                found.push({
                  element: tc,
                  kind: 'cell-no-paragraph',
                  message: `[B-1 structural gate] Table node '${node.id}' has a w:tc with no w:p paragraph — refusing to commit an invalid table. Remedy: write at least one paragraph into every cell, then retry.`,
                  remedy: 'write at least one paragraph into every cell, then retry',
                });
              }
              const tcPr = direct(tc, 'w:tcPr')[0];
              const gs = tcPr?.getElementsByTagName('w:gridSpan')[0] as Element | undefined;
              if (gs) {
                const v = parseInt(gs.getAttribute('w:val') || '1', 10);
                if (!Number.isFinite(v) || v < 1) {
                  found.push({
                    element: tc,
                    kind: 'grid-span',
                    message: `[B-1 structural gate] Table node '${node.id}' has w:gridSpan w:val='${gs.getAttribute('w:val')}' (must be >= 1) — refusing to commit an invalid table.`,
                    remedy: `set w:gridSpan w:val to an integer >= 1 on table node '${node.id}', then retry`,
                  });
                }
              }
            }
          }
        }
        const drawings = Array.from(el.getElementsByTagName('w:drawing')) as Element[];
        for (const drawing of drawings) {
          const container = (drawing.getElementsByTagName('wp:inline')[0] || drawing.getElementsByTagName('wp:anchor')[0]) as Element | undefined;
          if (!container) {
            found.push({
              element: drawing,
              kind: 'drawing-no-wrapper',
              message: `[B-1 structural gate] Node '${node.id}' has a w:drawing with no wp:inline/wp:anchor wrapper — refusing to commit an invalid drawing.`,
              remedy: `wrap the drawing in wp:inline or wp:anchor with wp:extent, wp:docPr, and a:graphic on node '${node.id}', then retry`,
            });
            continue;
          }
          if (container.getElementsByTagName('wp:extent').length === 0 || container.getElementsByTagName('wp:docPr').length === 0) {
            found.push({
              element: drawing,
              kind: 'drawing-no-extent-docpr',
              message: `[B-1 structural gate] Node '${node.id}' has a drawing missing wp:extent or wp:docPr — refusing to commit an invalid drawing.`,
              remedy: `add wp:extent and wp:docPr to the drawing wrapper on node '${node.id}', then retry`,
            });
          }
          if (container.getElementsByTagName('a:graphic').length === 0) {
            found.push({
              element: drawing,
              kind: 'drawing-no-graphic',
              message: `[B-1 structural gate] Node '${node.id}' has a drawing missing a:graphic — refusing to commit an invalid drawing.`,
              remedy: `add a:graphic to the drawing wrapper on node '${node.id}', then retry`,
            });
          }
        }
        const charts = Array.from(el.getElementsByTagName('c:chart')) as Element[];
        for (const chart of charts) {
          if (!chart.getAttribute('r:id')) {
            found.push({
              element: chart,
              kind: 'chart-no-rid',
              message: `[B-1 structural gate] Node '${node.id}' has a c:chart with no r:id relationship — refusing to commit an unresolvable chart.`,
              remedy: `relink the chart part (r:id) on node '${node.id}' or remove the chart reference, then retry`,
            });
          }
        }
      }
    }
    return found;
  }

  /**
   * The structural faults the document already has, by element, taken before a
   * batch runs. Only needed (and only computed) when the batch can reshape
   * table, chart or drawing content.
   */
  private structuralBaselineFor(ops: BaseOperation[]): StructuralBaseline | null {
    if (!this.batchTouchesStructuredContent(ops)) return null;
    const baseline: StructuralBaseline = new Map();
    for (const v of this.findStructuralViolations()) {
      const kinds = baseline.get(v.element) ?? new Set<string>();
      kinds.add(v.kind);
      baseline.set(v.element, kinds);
    }
    return baseline;
  }

  /**
   * R-4 helper: client-supplied id for an op. Top-level `id` is canonical;
   * `params.id` is an accepted alias by equation/callout pick() resolvers and
   * chart resolveChartOp, and the engine promotes it onto `op.id` at dispatch
   * (normalizeClientIdAlias) so insert/image/chart-insert executors — which
   * read `op.id` only — honor it too. The gate therefore checks both
   * identically, and the alias cannot bypass duplicate detection.
   */
  private static requestedClientId(op: BaseOperation): string | undefined {
    const fields = op as unknown as Record<string, unknown>;
    const rawTop: unknown = fields['id'];
    if (typeof rawTop === 'string' && rawTop) return rawTop;
    const params: unknown = fields['params'];
    if (typeof params === 'object' && params !== null) {
      const rawNested: unknown = (params as Record<string, unknown>)['id'];
      if (typeof rawNested === 'string' && rawNested) return rawNested;
    }
    return undefined;
  }

  /**
   * R-4 helper: true when the op mints a live node id from the client id.
   * Only these routes use `op.id` verbatim as the node id; other actions
   * either ignore `id` (footnote/field generate their own) or are
   * rejected at the schema gate, so live collision applies here only.
   */
  private static mintsNodeId(op: BaseOperation): boolean {
    const fields = op as unknown as Record<string, unknown>;
    const action = typeof fields['action'] === 'string' ? String(fields['action']) : '';
    if (action === 'insert' || action === 'callout') return true;
    if (action === 'equation') {
      const sub: unknown = fields['operation'] ?? (fields['params'] as Record<string, unknown> | undefined)?.['operation'];
      return sub === 'insert';
    }
    if (action === 'chart') {
      const sub: unknown = fields['operation'] ?? (fields['params'] as Record<string, unknown> | undefined)?.['operation'];
      return sub === undefined || sub === 'insert';
    }
    if (action === 'image') {
      const sub: unknown = fields['operation'] ?? (fields['params'] as Record<string, unknown> | undefined)?.['operation'];
      return sub === 'insert';
    }
    return false;
  }

  /**
   * R-4 alias normalization (dispatch-time, single point for both execute()
   * and executeBatch() via routeOperation): when top-level `id` is absent
   * and `params.id` is a non-empty string, promote it onto `op.id` so every
   * downstream reader sees the effective id. Equation/callout pick() and
   * chart resolveChartOp already accept the alias; insert/image/chart-insert
   * executors read `op.id` only, so without this the gate would reject ids
   * the executors then ignore. When both are present the top-level id stays
   * canonical (matches chart `op.id ?? params.id`); equation's own pick()
   * prefers params, so one op carrying two DIFFERENT ids is contradictory
   * input with per-executor precedence — avoided by callers, not merged here.
   */
  private static normalizeClientIdAlias(op: BaseOperation): void {
    const fields = op as unknown as Record<string, unknown>;
    const top: unknown = fields['id'];
    if (typeof top === 'string' && top) return;
    const params: unknown = fields['params'];
    if (typeof params === 'object' && params !== null) {
      const nested: unknown = (params as Record<string, unknown>)['id'];
      if (typeof nested === 'string' && nested) fields['id'] = nested;
    }
  }

  /** R-4 single-op gate: throws E_VALIDATION when the client id is already live. */
  private assertClientIdNotLive(op: BaseOperation): void {
    const customId = OperationEngine.requestedClientId(op);
    if (!customId) return;
    if (!OperationEngine.mintsNodeId(op)) return;
    for (const section of this.ast.sections ?? []) {
      for (const n of section.nodes ?? []) {
        if (n.id === customId) {
          throw new EngineValidationError(
            `Operation id '${customId}' collides with a live node id in this session.`,
            `An id you choose lasts for the session and must be unique among live nodes. Omit 'id' to get an id that is kept in the file, or re-read ids via inspect_document and retry with a fresh id distinct from '${customId}'.`
          );
        }
      }
    }
  }

  private validateOperation(op: BaseOperation): void {
    if (!op || typeof op !== 'object') {
      throw new EngineValidationError(
        'Operation must be an object.',
        "pass a canonical operation such as { action: 'replace', target: '<nodeId>', text: '...' }."
      );
    }
    if (!op.action || typeof op.action !== 'string') {
      throw new EngineValidationError(
        "Operation missing 'action' field.",
        'add action, e.g. { action: \'replace\', target, text } or { action: \'insert\', type, anchor, position }. Re-read ids via inspect_document.'
      );
    }
  }

  private unconvertibleEquations(operations: BatchPayload['operations']): { index: number; problem: string }[] {
    const doc = this.parser?.getDocumentDom();
    if (!doc) return [];
    return operations.flatMap((op, index) => {
      const action = this.resolveAction(op as BaseOperation);
      const equation = action === 'equation' ? equationOf(op as unknown as EquationOperation) : undefined;
      const found = [
        equation && equationProblem(doc, equation.latex, equation.mode),
        ...cellFormulas({ ...(op as unknown as Record<string, unknown>), action }).map((latex) => equationProblem(doc, latex, 'latex')),
      ].filter((problem): problem is string => !!problem);
      return found.map((problem) => ({ index, problem }));
    });
  }

  private generateHint(op: BaseOperation, errorMessage: string): string | undefined {
    // Stale node-id hint for every "not found" EXCEPT the word-level match
    // miss ("text ... not found in node ...", operations/style.ts), which
    // carries its own inspect-and-retry remedy that must not be overwritten.
    // Words that a `find` misses are not a missing node either: that error keeps its own advice.
    if (errorMessage.includes("not found") && !errorMessage.includes("not found in node") && !/The text .* was not found/s.test(errorMessage)) {
      return `Check if the target node ID is correct. Ids go stale when their block is deleted, and ids you chose yourself are session-scoped; re-read ids via inspect_document; locate current text with search_content, or append without an id via anchor:end.`;
    }
    if (errorMessage.includes("Version mismatch")) {
      return `The document has been updated since you last read it. Call inspect_document to get the latest versions.`;
    }
    return undefined;
  }

  private resolveAction(op: BaseOperation): string {
    const fields = op as unknown as Record<string, unknown>;
    let action = op.action;
    if (action === 'execute_operation' || action === 'execute_operations' || action === 'execute_batch' || action === 'operation') {
      const fallback: unknown = fields['type'] ?? fields['opType'] ?? fields['targetType'] ?? fields['op'] ?? 'insert';
      action = String(fallback);
    }
    return action;
  }

  /**
   * Anchor aliases 'start'/'end' for anchor-carrying ops (insert, move, and
   * equation/chart/image/field/callout/footnote inserts).
   *
   * Execution-time, order-sensitive: called per op inside the batch loop
   * AFTER prior ops in the batch applied, so 'end' means the CURRENT last
   * node — e.g. a clearDoc-style delete of the pre-batch tail followed by
   * { anchor:'end' } rebuilds without knowing survivor ids. 'start' is the
   * current first node. `position` applies relative to the resolved node
   * unchanged (end+after = append, start+before = prepend). Exact lowercase
   * match only — real node ids (including 'End'/'START') pass through
   * untouched. An empty document (zero live nodes) fails closed with
   * E_VALIDATION + remedy.
   */
  private static isAnchorAlias(value: unknown): boolean {
    return anchorAliasOf(value) !== null;
  }

  private resolveAnchorAlias(op: BaseOperation): void {
    const fields = op as unknown as Record<string, unknown>;
    const holders: Record<string, unknown>[] = [fields];
    const params: unknown = fields['params'];
    if (typeof params === 'object' && params !== null) {
      holders.push(params as Record<string, unknown>);
    }
    let aliasSeen: string | null = null;
    for (const h of holders) {
      if (OperationEngine.isAnchorAlias(h['anchor'])) {
        aliasSeen = h['anchor'] as string;
      }
    }
    if (aliasSeen === null) return;
    // `position` is optional with an alias: start means before the first block, end after the last.
    for (const h of holders) {
      const alias = anchorAliasOf(h['anchor']);
      if (alias !== null && h['position'] === undefined) h['position'] = alias === 'start' ? 'before' : 'after';
    }
    let first: string | undefined;
    let last: string | undefined;
    for (const section of this.ast.sections ?? []) {
      for (const n of section.nodes ?? []) {
        if (typeof n.id !== 'string' || !n.id) continue;
        if (first === undefined) first = n.id;
        last = n.id;
      }
    }
    if (first === undefined || last === undefined) {
      throw new EngineValidationError(
        `Cannot resolve anchor '${aliasSeen}': the document has no live nodes.`,
        `The 'start'/'end' anchors resolve to the first/last live node at execution time; an empty document has neither. Start from a non-empty document (a blank template ships one paragraph) and retry, or re-read ids via inspect_document.`
      );
    }
    for (const h of holders) {
      const alias = anchorAliasOf(h['anchor']);
      if (alias === 'start') h['anchor'] = first;
      else if (alias === 'end') h['anchor'] = last;
      if (alias !== null) anchoredByAlias.add(h);
    }
  }

  private routeOperation(op: BaseOperation, allowedDir?: string): unknown {
    try {
      // Only another accept or reject can run on a model that is out of date.
      if (!OperationEngine.isRevisionResolution(op)) this.settleRevisionRefresh();
      const hadEvenPart = !!this.parser && writesEvenPagePart(op) && hasEvenPagePart(this.parser);
      const out = this.routeOperationCore(op, allowedDir);
      const note = this.parser && followEvenPages(op, this.parser, this.ast, hadEvenPart);
      return note ? { ...((out ?? {}) as object), warnings: [...collectRouteWarnings(out), note] } : out;
    } finally {
      // Edits made through a table-cell address belong to the table node: fold them in.
      syncCellStandIns(this.ast);
    }
  }

  private static isRevisionResolution(op: BaseOperation): boolean {
    const fields = op as unknown as { action?: string; operation?: string };
    return fields.action === 'trackedChange' && ['acceptAll', 'rejectAll', 'accept', 'reject'].includes(fields.operation ?? '');
  }

  /** Brings the model in line with the document after a run of accept or reject operations, and bumps the version of each block that changed. */
  /** A batch that removes something cited says what becomes of the references, or it is refused. */
  private settleBrokenReferences(broken: ReturnType<typeof brokenReferences>, operations: BaseOperation[]): void {
    const asked = operations
      .map((op) => ({ op: op as BaseOperation & { references?: unknown; params?: { references?: unknown }; trackChanges?: boolean } }))
      .find(({ op }) => (op.references ?? op.params?.references) !== undefined)?.op;
    if (!asked) {
      const cited = [...new Set(broken.map(({ target }) => target.replace(/^_Ref_/i, '').replace('_', ':')))];
      const places = [...new Set(broken.map(({ field }) => `"${textWithMath(field.paragraph as Element).slice(0, 60)}"`))].slice(0, 5);
      throw toError('E_VALIDATION', `${cited.join(', ')} is still cited by ${broken.length} reference(s), in ${places.join(', ')}`,
        "add references:'convert-to-text' or references:'remove' to the delete, or delete the references first.");
    }
    const mode = (asked.references ?? asked.params?.references) as 'convert-to-text' | 'remove';
    const track = trackingRequested(asked, this.ast.settings.trackChanges)
      ? { ...revisionStampOf(asked, this.ast.settings.defaultAuthor), next: () => takeRevisionId(this.ast) }
      : undefined;
    for (const { field } of broken) unlinkReference(field, mode, track);
  }

  private numberingContext(): NumberingContext {
    return { styles: stylesFromDom(this.parser?.getStylesDom()), numbering: this.ast.numbering };
  }

  private followNumbers(before: Map<Element, string>, brokenBefore: Set<Element>, operations: BaseOperation[]): void {
    const body = elementsNamed(this.parser!.getDocumentDom(), 'w:body')[0];
    const broken = brokenReferences(body).filter(({ field }) => !brokenBefore.has(field.begin));
    if (broken.length > 0) this.settleBrokenReferences(broken, operations);
    const changes = renumberFields(body, this.numberingContext(), before);
    const paragraphs = [...changes.map((change) => change.paragraph), ...broken.flatMap(({ field }) => field.paragraph ?? [])];
    if (paragraphs.length === 0) return;
    const nodes = new Map(this.ast.sections.flatMap((section) => section.nodes).map((node): [Element, DocumentNode] => [node.xml as Element, node]));
    const stale = new Set<DocumentNode>();
    for (const paragraph of paragraphs) {
      for (let el: Element | null = paragraph; el; el = el.parentNode as Element | null) {
        const node = nodes.get(el);
        if (node) { stale.add(node); break; }
      }
    }
    for (const node of stale) {
      const element = node.xml as Element;
      node.metadata.text = node.type === 'equation' ? node.metadata.text : textWithMath(element);
      node.checksum = calculateNodeChecksumSync(new XMLSerializer().serializeToString(element));
    }
  }

  private settleRevisionRefresh(): void {
    const before = this.owedRevisionRefresh;
    this.owedRevisionRefresh = null;
    if (!before || !this.parser) return;
    refreshAstInPlace(this.ast, this.parser);
    // Found by its element first: an id can change (a move that is rejected), and the block must not start at version 1 again.
    const byElement = new Map([...before.values()].map((old) => [old.element, old] as const));
    for (const node of this.ast.sections.flatMap(section => section.nodes)) {
      const here = byElement.get(node.xml as Element);
      const named = before.get(node.id);
      const old = here ?? named;
      // An id that another block had before comes with its version, so that no version handed out earlier passes again.
      if (old) node.version = Math.max(old.version, named?.version ?? 0) + (old.xml === (node.xml as Element).toString() && (!named || named === old) ? 0 : 1);
    }
  }

  /** Every block the document holds now, to tell the blocks that an operation adds from those it found. */
  /**
   * The blocks that are there now, to tell new ones from them after an operation. The set is built at the first question:
   * most documents never ask (no table above a new block), and building it for every insert cost the square of the document.
   */
  private blockNodes(): { has: (node: unknown) => boolean } {
    const before = this.ast.sections.map((section) => section.nodes.slice());
    let set: Set<unknown> | null = null;
    return { has: (node) => (set ??= new Set<unknown>(before.flat())).has(node) };
  }

  /**
   * Two tables with no paragraph between them touch in Word (LibreOffice leaves a gap, which hid it), and a
   * table has no spacing of its own. A callout is a one-cell table. After an operation added a table or a
   * callout, an empty paragraph goes between it and a table that sits right before or after it. The
   * paragraph is an ordinary one: a caller can restyle or delete it.
   */
  private separateTouchingTables(known: { has: (node: unknown) => boolean }): void {
    const elementAfter = (el: Element): Element | null => {
      let next = el.nextSibling;
      while (next && next.nodeType !== 1) next = next.nextSibling;
      return next as Element | null;
    };
    // Each gap goes before the second table of a touching pair: an insert after the first table would join
    // the chain of inserts anchored to it and land behind the callout that was just added.
    const gaps: Array<{ before: string }> = [];
    for (const section of this.ast.sections) {
      const nodes = section.nodes;
      for (let i = 0; i < nodes.length; i++) {
        const node = nodes[i];
        if (node.type !== 'table' || known.has(node)) continue;
        const before = nodes[i - 1];
        if (before && before.type === 'table' && elementAfter(before.xml as Element) === (node.xml as Element)) gaps.push({ before: node.id });
        const after = nodes[i + 1];
        if (after && after.type === 'table' && elementAfter(node.xml as Element) === (after.xml as Element)) gaps.push({ before: after.id });
      }
    }
    for (const gap of gaps) {
      const id = this.freeBlockId(`gap_${gap.before}`);
      executeInsert(
        { action: 'insert', type: 'paragraph', anchor: gap.before, position: 'before', text: '', id } as InsertOperation,
        this.ast, this.parser, this.activeGuide, { set: null },
      );
      executeStyle({ action: 'style', target: id, spacingAfter: 0 } as StyleOperation, this.ast);
    }
  }

  /**
   * A table has no spacing of its own, so a block that an operation adds right under a table sits against the
   * bottom border. Such a block gets 12 pt of space above it (the value that compose has always used), unless
   * it names a paragraph style (a heading has its own spacing), already has space above it set, or is a page or
   * section break. A caller can change it with a `style` operation.
   */
  private spaceBlocksAfterTable(known: { has: (node: unknown) => boolean }): void {
    const elementAfter = (el: Element): Element | null => {
      let next = el.nextSibling;
      while (next && next.nodeType !== 1) next = next.nextSibling;
      return next as Element | null;
    };
    for (const section of this.ast.sections) {
      const nodes = section.nodes;
      for (let i = 1; i < nodes.length; i++) {
        const node = nodes[i];
        const above = nodes[i - 1];
        if (above.type !== 'table' || !['paragraph', 'image', 'equation'].includes(node.type) || known.has(node)) continue;
        if (elementAfter(above.xml as Element) !== (node.xml as Element)) continue;
        const el = node.xml as Element;
        if (el.getElementsByTagName('w:sectPr').length > 0) continue;
        const breaks = Array.from(el.getElementsByTagName('w:br'));
        if (breaks.some((br) => br.getAttribute('w:type') === 'page')) continue;
        const pPr = Array.from(el.childNodes).find((c) => c.nodeType === 1 && (c as Element).tagName === 'w:pPr') as Element | undefined;
        if (pPr?.getElementsByTagName('w:pStyle').length) continue;
        const spacing = pPr?.getElementsByTagName('w:spacing')[0];
        if (spacing?.hasAttribute('w:before') || spacing?.hasAttribute('w:beforeLines') || spacing?.hasAttribute('w:beforeAutospacing')) continue;
        executeStyle({ action: 'style', target: node.id, spacingBefore: 240 } as StyleOperation, this.ast);
      }
    }
  }

  /**
   * A table that `insert` made takes the guide's header fill and alternating row fill (header text turns light on a dark fill),
   * unless the operation names its own `headerFill` or `zebraFill`. Without a guide and without those fields the table stays
   * plain.
   */
  private shadeNewTable(op: Record<string, unknown>, known: { has: (node: unknown) => boolean }): void {
    const hex = (v: unknown): string | undefined => (typeof v === 'string' && /^#?[0-9A-Fa-f]{6}$/.test(v) ? v.replace(/^#/, '').toUpperCase() : undefined);
    const params = (op['params'] as Record<string, unknown> | undefined) ?? {};
    const headerFill = hex(params['headerFill'] ?? op['headerFill']) ?? hex(this.activeGuide?.tables?.headerFill);
    const zebraFill = hex(params['zebraFill'] ?? op['zebraFill']) ?? hex(this.activeGuide?.tables?.alternatingFill);
    if (!headerFill && !zebraFill) return;
    const table = this.ast.sections.flatMap((s) => s.nodes).find((n) => n.type === 'table' && !known.has(n));
    if (!table) return;
    const rows = (table.xml as Element).getElementsByTagName('w:tr').length;
    const cols = (table.xml as Element).getElementsByTagName('w:tr')[0]?.getElementsByTagName('w:tc').length ?? 0;
    if (headerFill) {
      for (let c = 1; c <= cols; c++) {
        executeTable({ action: 'table', target: table.id, operation: 'setCellShading', rowIndex: 1, colIndex: c, fill: headerFill } as unknown as TableOperation, this.ast, this.activeGuide);
      }
    }
    if (zebraFill && rows > 2) {
      executeTable({ action: 'table', target: table.id, operation: 'setShading', fill: zebraFill, zebra: true } as unknown as TableOperation, this.ast, this.activeGuide);
    }
  }

  private freeBlockId(base: string): string {
    const taken = new Set(this.ast.sections.flatMap((section) => section.nodes.map((n) => n.id)));
    let id = base;
    for (let n = 2; taken.has(id); n++) id = `${base}${n}`;
    return id;
  }

  /**
   * Routes one operation. A property edit (formatting, alignment, a list, a table look, a page setup) made while tracking
   * is on records what it changed; see ooxml/property-tracker.ts. Every other edit is tracked by its own executor.
   */
  /** Routes one operation with the palette names of the guide in use standing for its colours. */
  private routeOperationCore(op: BaseOperation, allowedDir?: string): unknown {
    const p = this.activeGuide?.palette;
    return withPalette({ primary: p?.primary, secondary: p?.secondary, accent: p?.accent, 'neutral-dark': p?.neutralDark, 'neutral-light': p?.neutralLight }, () => this.routeTracked(op, allowedDir));
  }

  private routeTracked(op: BaseOperation, allowedDir?: string): unknown {
    const entry = trackingEntryOf(op);
    if (entry?.cls === 'property' && trackingRequested(op, this.ast.settings.trackChanges)) {
      const scope = this.propertyScope(op);
      if (scope) {
        const stamp = revisionStampOf(op, this.ast.settings.defaultAuthor);
        const { result, ids } = trackPropertyChanges(scope, { author: stamp.author, date: stamp.date, next: () => takeRevisionId(this.ast) }, () => this.routeOperationBody(op, allowedDir));
        if (!ids.length) return result;
        const base = result && typeof result === 'object' ? (result as Record<string, unknown>) : {};
        return { ...base, revisionIds: [...(Array.isArray(base.revisionIds) ? (base.revisionIds as number[]) : []), ...ids] };
      }
    }
    // An edit that only adds content (a link, a note reference, a field, an equation, a callout, a cover page, a picture, a chart)
    // is recorded by finding what it added; see ooxml/content-tracker.ts.
    if (entry?.cls === 'content' && ADDS_CONTENT.has(trackingKeyOf(op)) && trackingRequested(op, this.ast.settings.trackChanges)) {
      const toPart = this.headerFooterFieldTarget(op);
      if (toPart && this.parser) return this.trackFieldInPart(op, toPart, allowedDir);
      const body = this.parser?.getDocumentDom()?.documentElement;
      if (body) {
        const stamp = revisionStampOf(op, this.ast.settings.defaultAuthor);
        const ctx = { author: stamp.author, date: stamp.date, next: () => takeRevisionId(this.ast) };
        const plain = () => this.routeOperationBody(op, allowedDir);
        const run = plain;
        const { result, ids: added } = trackingKeyOf(op) === 'section.split'
          ? trackSectionBreak(body as unknown as Element, ctx, run, (breakParagraph, after) => {
              // The break now ends its section in a paragraph of its own; list it after the paragraph that held it.
              for (const section of this.ast.sections) {
                const at = section.nodes.findIndex((node) => node.xml === after);
                if (at === -1) continue;
                section.nodes.splice(at + 1, 0, sectionBreakNode(breakParagraph, `${section.id}:${at}`));
                return;
              }
            })
          : trackAddedContent([body as unknown as Element], ctx, run);
        const ids = added;
        if (!ids.length) return result;
        const base = result && typeof result === 'object' ? (result as Record<string, unknown>) : {};
        return { ...base, revisionIds: [...(Array.isArray(base.revisionIds) ? (base.revisionIds as number[]) : []), ...ids] };
      }
    }
    return this.routeOperationBody(op, allowedDir);
  }

  /** The destination of a page number or word count field: 'header' or 'footer' when it goes into a part, else undefined (the body). */
  private headerFooterFieldTarget(op: BaseOperation): 'header' | 'footer' | undefined {
    const key = trackingKeyOf(op);
    if (key !== 'field.insertPageNumber' && key !== 'field.insertWordCount') return undefined;
    const o = op as unknown as { target?: unknown; params?: { target?: unknown } };
    const target = o.target ?? o.params?.target;
    return target === 'header' || target === 'footer' ? target : undefined;
  }

  /**
   * A tracked page number or word count that goes into a header or footer: the field is added to the part, and the part is compared with what it was, so
   * that what was added is marked as an insertion (the body's content tracker does not see header and footer parts).
   */
  private trackFieldInPart(op: BaseOperation, targetType: 'header' | 'footer', allowedDir?: string): unknown {
    const parser = this.parser as DocxParser;
    const before = snapshotParts(parser);
    const result = this.routeOperationBody(op, allowedDir);
    const stamp = revisionStampOf(op, this.ast.settings.defaultAuthor);
    const ctx = { author: stamp.author, date: stamp.date, next: () => takeRevisionId(this.ast) };
    const ids: number[] = [];
    const after = snapshotParts(parser);
    for (const [partPath, xml] of after) {
      if (before.get(partPath) === xml) continue;
      const rId = Object.entries(this.ast.relationships).find(([, rel]) => `word/${rel.target.replace(/^\/?word\//, '')}` === partPath)?.[0];
      if (!rId) continue;
      ids.push(...trackPartChange(parser, this.ast, targetType, { rId, partPath }, before.get(partPath) ?? null, ctx));
    }
    if (ids.length === 0) return result;
    const base = result && typeof result === 'object' ? (result as Record<string, unknown>) : {};
    return { ...base, revisionIds: [...(Array.isArray(base.revisionIds) ? (base.revisionIds as number[]) : []), ...ids] };
  }

  /** The parts of the document whose properties a tracked property edit may change. */
  private propertyScope(op: BaseOperation): Element[] | undefined {
    const o = op as unknown as Record<string, unknown> & { action: string; params?: Record<string, unknown> };
    const action = this.resolveAction(op);
    if (action === 'pageSetup' || action === 'pageBorder' || action === 'section') {
      const dom = this.parser?.getDocumentDom();
      if (!dom) return undefined;
      const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      return Array.from(dom.getElementsByTagNameNS(W, 'sectPr')).filter(el => {
        for (let n = el.parentNode; n; n = n.parentNode) if (n.nodeType === 1 && ['sectPrChange', 'pPrChange'].includes((n as Element).localName)) return false;
        return true;
      }) as Element[];
    }
    if (['style', 'clearFormat', 'namedStyle', 'list', 'table'].includes(action)) {
      const raw = o.target ?? o.params?.target;
      const ids = Array.isArray(raw) ? raw : raw !== undefined ? [raw] : [];
      const found: Element[] = [];
      for (const id of ids) {
        const node = findNode(this.ast, id);
        if (node?.xml) found.push(node.xml as unknown as Element);
      }
      return found.length ? found : undefined;
    }
    return undefined;
  }

  /**
   * A formatting edit (`style`, `namedStyle`, `clearFormat`) on the paragraphs of a header or footer part. With tracking on, the old formatting
   * of each named paragraph is recorded (`w:rPrChange`, `w:pPrChange`), as it is for a body paragraph.
   */
  private formatHeaderFooter(op: BaseOperation, view: DocumentAST, run: () => void): { warnings?: string[]; revisionIds?: number[] } | undefined {
    const raw = (op as unknown as { target?: unknown; params?: { target?: unknown } }).target ?? (op as unknown as { params?: { target?: unknown } }).params?.target;
    const ids = Array.isArray(raw) ? raw : raw !== undefined ? [raw] : [];
    const scope = ids.map((id) => findNode(view, id as string)?.xml).filter((x): x is NonNullable<typeof x> => x !== undefined) as unknown as Element[];
    // A key that `style` does not read is reported, as for a body paragraph.
    const ignored = this.resolveAction(op) === 'style' ? unknownStyleKeyWarnings(op as StyleOperation) : [];
    let revisionIds: number[] = [];
    if (scope.length > 0 && trackingRequested(op, this.ast.settings.trackChanges)) {
      const stamp = revisionStampOf(op, this.ast.settings.defaultAuthor);
      revisionIds = trackPropertyChanges(scope, { author: stamp.author, date: stamp.date, next: () => takeRevisionId(this.ast) }, run).ids;
    } else {
      run();
    }
    if (ignored.length === 0 && revisionIds.length === 0) return undefined;
    return { ...(ignored.length > 0 ? { warnings: ignored } : {}), ...(revisionIds.length > 0 ? { revisionIds } : {}) };
  }

  /**
   * `fill`: each placeholder that a name stands for is replaced as a `replace` operation would, so a header, a cell and a tracked change are handled
   * as they are there. Every name is checked before the first replacement.
   */
  /** The place that a picture insert makes: `placeholder:{name}` names it, and a sample picture is the place `logo` unless named. */
  private picturePlaceFor(op: BaseOperation): { mark: string; bookmarkId: number } | undefined {
    const sample = (op as { sample?: unknown }).sample !== undefined;
    const mark = placeholderOf(op);
    if (!mark && !sample) return undefined;
    const name = mark?.name ?? (sample ? 'logo' : undefined);
    if (name === undefined) throw new EngineValidationError('a picture place needs a name.', 'pass placeholder: {"name":"logo"}, which fill then takes.');
    if (!this.parser) throw new EngineValidationError('a picture place needs the whole document.', 'open the document from a file or a buffer.');
    return newPicturePlace(this.parser, this.ast, name);
  }

  private fill(op: BaseOperation, allowedDir?: string): unknown {
    if (!this.parser) throw new EngineValidationError('fill needs the whole document.', 'open the document from a file or a buffer.');
    const fields = op as unknown as { values?: Record<string, unknown>; all?: boolean; trackChanges?: boolean; author?: string; date?: string };
    const values = Object.entries(fields.values ?? {});
    if (values.length === 0 || values.some(([, value]) => typeof value !== 'string' && (typeof value !== 'object' || value === null || Array.isArray(value)))) {
      throw new EngineValidationError('fill needs values, each a text or a picture.', 'pass {"action":"fill","values":{"client":"Acme","logo":{"filePath":"logo.png"}}}.');
    }
    const steps = planFill(listPlaceholders(this.parser, this.ast), values as Array<[string, string | PictureSource]>, fields.all === true, { all: 'all:true' }, listPicturePlaces(this.parser, this.ast));
    const stamp = { ...(fields.trackChanges !== undefined ? { trackChanges: fields.trackChanges } : {}), ...(fields.author !== undefined ? { author: fields.author } : {}), ...(fields.date !== undefined ? { date: fields.date } : {}) };
    const warnings: string[] = [];
    const revisionIds: number[] = [];
    for (const step of steps) {
      if ('mark' in step) {
        revisionIds.push(...fillPicturePlace(step.mark, step.picture, { action: 'image', ...stamp } as unknown as BaseOperation, this.ast, this.parser, allowedDir));
        continue;
      }
      const out = this.routeOperationCore({ action: 'replace', ...step, all: true, ...stamp } as unknown as BaseOperation, allowedDir);
      // The count that `replace` reports says nothing here: fill names every place itself. Other notes are passed on.
      warnings.push(...collectRouteWarnings(out).filter((w) => !/^Replaced \d+ occurrences? of /.test(w)));
      revisionIds.push(...((out as { revisionIds?: number[] } | null | undefined)?.revisionIds ?? []));
    }
    return { ...(warnings.length > 0 ? { warnings: [...new Set(warnings)] } : {}), ...(revisionIds.length > 0 ? { revisionIds } : {}) };
  }

  private routeOperationBody(op: BaseOperation, allowedDir?: string): unknown {
    // R-4: promote the params.id alias before any executor reads op.id.
    OperationEngine.normalizeClientIdAlias(op);
    const action = this.resolveAction(op);
    const fields = op as unknown as Record<string, unknown> & { action: string; operation?: string };
    assertNoCellAddress(action, fields, this.ast);
    if (action !== 'insert') this.insertParaIds = null;
    if (action === 'fill') return this.fill(op, allowedDir);
    const newPicture = (action === 'image' && fields.operation === 'insert') || (action === 'insert' && fields['type'] === 'image');
    if (!newPicture && (action === 'style' || action === 'insert')) {
      const mark = placeholderOf(op);
      if (mark && this.parser) preparePlaceholder(this.parser, mark);
    }
    if (action === 'image' && fields.operation === 'replace') return executeReplacePicture(op, this.ast, this.parser, allowedDir);
    const place = newPicture ? this.picturePlaceFor(op) : undefined;
    // A table or picture for a header or footer is made on a stand-in and moved into the part.
    const inPart = runDrawingInPart(op, this.ast, this.parser, (view, call) =>
      action === 'image' || call['type'] === 'image'
        ? executeImage({ ...call, action: 'image', operation: 'insert' } as unknown as ImageOperation, view, undefined, allowedDir, place)
        : executeInsert(call as unknown as InsertOperation, view, this.parser, this.activeGuide, { set: null }));
    if (inPart) return inPart;
    // A table of a header or footer is named `header:table:1`, and the table and formatting operations take that.
    const onPartTable = runOnPartTable(op, this.ast, this.parser, (view, call) => {
      switch (action) {
        case 'table': {
          let done: ReturnType<typeof executeTable> | undefined;
          const tracked = this.formatHeaderFooter(call, view, () => { done = executeTable(call as TableOperation, view, this.activeGuide); });
          return { ...done, ...tracked, warnings: [...(done?.warnings ?? []), ...(tracked?.warnings ?? [])] };
        }
        case 'style': return this.formatHeaderFooter(call, view, () => executeStyle(call as StyleOperation, view));
        case 'clearFormat': return this.formatHeaderFooter(call, view, () => executeClearFormat(call as ClearFormatOperation, view));
        case 'namedStyle': return this.formatHeaderFooter(call, view, () => executeNamedStyle(call as NamedStyleOperation, view, this.parser));
        case 'replace': return executeReplace(call as ReplaceOperation, view, this.parser);
        default: throw new EngineValidationError(`'${action}' does not act on a header or footer table.`, 'use table, style, clearFormat, namedStyle or replace.');
      }
    });
    if (onPartTable) return onPartTable;
    if (action === 'insert' || newPicture) {
      const inCell = runInsertInCell(op, this.ast, this.parser, (view, call, cellParser) => (newPicture
        ? executeImage({ ...(call as unknown as Record<string, unknown>), action: 'image', operation: 'insert' } as unknown as ImageOperation, view, cellParser, allowedDir, place)
        : executeInsert(call as InsertOperation, view, this.parser, this.activeGuide, { set: null })));
      if (inCell) return inCell;
    }
    // A replace of text in the whole document reaches headers, footers and notes too, as Word's Replace All does.
    if (action === 'replace' && this.parser && replacesInDocument(op)) {
      return replaceEverywhere(op, this.ast, this.parser, (view) => executeReplace(op as ReplaceOperation, view, this.parser));
    }
    // A paragraph of a header or footer is named by its id like any other, and the same operation edits it.
    const onPart = runOnHeaderFooterParagraph(op, action, this.ast, this.parser, (view) => {
      switch (action) {
        case 'replace': return executeReplace(op as ReplaceOperation, view, this.parser);
        case 'style': return this.formatHeaderFooter(op, view, () => executeStyle(op as StyleOperation, view));
        case 'namedStyle': return this.formatHeaderFooter(op, view, () => executeNamedStyle(op as NamedStyleOperation, view, this.parser));
        case 'clearFormat': return this.formatHeaderFooter(op, view, () => executeClearFormat(op as ClearFormatOperation, view));
        case 'delete': return executeDelete(op as DeleteOperation, view, this.parser);
        default: return executeInsert(op as InsertOperation, view, this.parser, this.activeGuide, { set: null });
      }
    });
    if (onPart) return onPart;
    switch (action) {
      case 'replace': return executeReplace(op as ReplaceOperation, this.ast, this.parser);
      case 'style': {
        executeStyle(op as StyleOperation, this.ast);
        // A key the op does not read is still dropped, as before, but the caller is told which one.
        const ignored = unknownStyleKeyWarnings(op as StyleOperation);
        return ignored.length > 0 ? { warnings: ignored } : undefined;
      }
      case 'clearFormat': return executeClearFormat(op as ClearFormatOperation, this.ast);
      case 'insert': {
        // M3 backward-compat: insert+type:image/chart rewrites to the
        // dedicated image/chart ops (explicit, documented in
        // operation-schema.ts — never a silent drop). Prefer
        // {action:'image',operation:'insert',...} /
        // {action:'chart',...} for new code. Missing media args throw
        // with remedy from executeImage/executeChart (no silent no-op).
        const insertType: unknown = fields['type'];
        if (insertType === 'image') {
          fields['action'] = 'image';
          fields['operation'] = 'insert';
          // Legacy EMU names are aliases of width and height.
          for (const [legacy, canonical] of [['widthEmu', 'width'], ['heightEmu', 'height']] as const) {
            const legacyValue = fields[legacy];
            if (legacyValue === undefined) continue;
            if (fields[canonical] !== undefined && fields[canonical] !== legacyValue) {
              throw toError(
                'E_VALIDATION',
                `insert type:image received both ${canonical} and ${legacy} with different values`,
                `pass only ${canonical} (EMU)`
              );
            }
            fields[canonical] = legacyValue;
            delete fields[legacy];
          }
          this.insertParaIds = null;
          const knownImages = this.blockNodes();
          const insertedImage = executeImage(op as unknown as ImageOperation, this.ast, this.parser, allowedDir, place);
          this.spaceBlocksAfterTable(knownImages);
          return insertedImage;
        }
        if (insertType === 'chart') {
          fields['action'] = 'chart';
          fields['operation'] = 'insert';
          this.insertParaIds = null;
          return executeChart(op as unknown as ChartOperation, this.ast, this.parser, this.activeGuide);
        }
        this.insertParaIds ??= { set: null };
        if (insertType === 'table') {
          const known = this.blockNodes();
          const inserted = executeInsert(op as InsertOperation, this.ast, this.parser, this.activeGuide, this.insertParaIds);
          this.shadeNewTable(op as unknown as Record<string, unknown>, known);
          this.separateTouchingTables(known);
          return inserted;
        }
        const knownBlocks = this.blockNodes();
        const insertedBlock = executeInsert(op as InsertOperation, this.ast, this.parser, this.activeGuide, this.insertParaIds);
        this.spaceBlocksAfterTable(knownBlocks);
        return insertedBlock;
      }
      case 'delete': return executeDelete(op as DeleteOperation, this.ast, this.parser);
      case 'move': return executeMove(op as MoveOperation, this.ast, this.parser);
      case 'table': return executeTable(op as TableOperation, this.ast, this.activeGuide, this.parser);
      case 'section': return executeSection(op as SectionOperation, this.ast, this.parser);
      case 'pageSetup': return executePageSetup(op as PageSetupOperation, this.ast, this.parser);
      case 'namedStyle': return executeNamedStyle(op as NamedStyleOperation, this.ast, this.parser);
      case 'field': return executeField(op as FieldOperation, this.ast, this.parser);
      case 'equation': {
        const known = this.blockNodes();
        const inserted = executeEquation(op as EquationOperation, this.ast, this.parser);
        this.spaceBlocksAfterTable(known);
        return inserted;
      }
      case 'list': return executeList(op as ListOperation, this.ast, this.parser);
      case 'headerFooter': return executeHeaderFooter(op as HeaderFooterOperation, this.ast, this.parser);
      case 'chart': return executeChart(op as ChartOperation, this.ast, this.parser, this.activeGuide);
      case 'image': {
        const known = this.blockNodes();
        const inserted = executeImage(op as ImageOperation, this.ast, this.parser, allowedDir, place);
        this.spaceBlocksAfterTable(known);
        return inserted;
      }
      case 'callout': {
        const known = this.blockNodes();
        const inserted = executeCallout(op as CalloutOperation, this.ast, this.parser, this.activeGuide);
        this.separateTouchingTables(known);
        return inserted;
      }
      case 'footnote': return executeFootnote(op as FootnoteOperation, this.ast, this.parser);
      case 'endnote': return executeEndnote(op as EndnoteOperation, this.ast, this.parser);
      case 'watermark': return executeWatermark(op as WatermarkOperation, this.ast, this.parser);
      case 'pageBorder': return executePageBorder(op as PageBorderOperation, this.ast, this.parser);
      case 'hyperlink':
      case 'bookmark': return executeHyperlink(op as HyperlinkOperation, this.ast, this.parser);
      case 'comment':
        if (!this.parser) throw new Error("Parser is required for comment operations");
        return executeComment(op as CommentOperation, this.ast, this.parser);
      case 'trackedChange': {
        if (!this.parser) throw new Error("Parser is required for trackedChange operations");
        const tracked = op as TrackedChangeOperation;
        if (tracked.operation === 'acceptAll' || tracked.operation === 'rejectAll' || tracked.operation === 'accept' || tracked.operation === 'reject') {
          const before = this.owedRevisionRefresh ?? new Map(this.ast.sections.flatMap(section => section.nodes).map(node => [node.id, {
            version: node.version,
            xml: (node.xml as Element).toString(),
            element: node.xml as Element,
          }]));
          const resolution = executeTrackedChange(tracked, this.ast, this.parser);
          // Nothing was resolved, so the document is as it was and the model needs no refresh. Re-reading a large
          // document costs most of the time of a call, and an accept or reject with nothing pending is common.
          if (resolution && 'resolved' in resolution && resolution.resolved === 0 && !this.owedRevisionRefresh) return resolution;
          // The model is refreshed when something needs it (see owedRevisionRefresh), not after each operation.
          this.owedRevisionRefresh = before;
          return resolution;
        }
        return executeTrackedChange(tracked, this.ast, this.parser);
      }
      case 'metadata': return executeMetadata(op as MetadataOperation, this.ast, this.parser);
      default:
        // BX-10: loud unknown-op error — carry the received value, the valid
        // set, and the self-correction hint. The old bare message
        // (`Unsupported operation: ${op.action}`) gave the model nothing to
        // correct with (insert.ts:203 and trackedChange.ts:16 remain with
        // their owners — NOT touched here).
        throw new Error(
          `Unknown operation '${String(fields['action'])}' (resolved '${action}'). ` +
            `Supported: replace, style, clearFormat, insert, delete, move, table, section, pageSetup, ` +
          `namedStyle, field, equation, list, headerFooter, chart, image, callout, ` +
          `footnote, endnote, watermark, pageBorder, coverPage, hyperlink, bookmark, comment, trackedChange, metadata, fill. ` +
          `Re-read the current structure with inspect_document and retry with a supported action.`
        );
    }
  }

  private rollback(snapshot: DocumentAST) {
    // OX-06 symmetry: the headless no-parser path must rewind EVERYTHING the
    // parser-attached path rewinds (sections + all shared maps + metadata +
    // nextChangeId). Restoring sections alone leaked styles/numbering/rels/
    // headers/footers/media mutations back into the live AST via the shared
    // references that cloneAST (BX-02) now deep-copies. Best-effort legacy
    // path — the live document DOM still cannot be rewound without a parser.
    // Silent by design; the typed ExecutionResult is the channel.
    this.ast.sections = snapshot.sections;
    this.ast.styles = snapshot.styles;
    this.ast.numbering = snapshot.numbering;
    this.ast.relationships = snapshot.relationships;
    this.ast.headers = snapshot.headers;
    this.ast.footers = snapshot.footers;
    this.ast.mediaFiles = snapshot.mediaFiles;
    this.ast.metadata = snapshot.metadata;
    this.ast.settings = snapshot.settings;
    this.ast.nextChangeId = snapshot.nextChangeId;
  }
}
