// MS-Q2b PART1_QUALITY Q2.2: verbatim split from lib/mcp-tool-adapter.ts (lines 1078-1118 + 1129-1474).
// Zero logic edits.
import { type PageDescription } from '../../../../internal';
import { describeStylePalette, ensureAstraGitRepo, getHistory, readDocument, readPendingNormalizations, summarizeStyleGuide, packageNotes, type OutlineCounts, type StyleGuideSummary, type StylePaletteSummary } from '../../../../internal';
import type { McpSessionStore } from '../../session-store';
import {
  mcpErrorFrom,
  invalidInput,
} from '../errors';
import type { McpErrorShape } from '../errors';
import { openValidationTimeoutMs, validateAtOpen, type OpenValidationField } from '../baseline-gate';
import { OpenDocumentSchema, InspectDocumentSchema } from '../schemas';

export async function handleOpenDocument(
  store: McpSessionStore,
  input: unknown
): Promise<{ ok: true; sessionId: string; revision: number; summary: unknown; evicted: string[]; pendingNormalizations: string[]; validation: OpenValidationField; original?: import('../../../../internal').OriginalInfo; originalWarning?: string; packageNotes?: import('../../../../internal').PackageReport & { warnings: string[] } } | McpErrorShape> {
  const parsed = OpenDocumentSchema.safeParse(input);
  if (!parsed.success) {
    const detail = parsed.error.issues.map((i) => `${i.path.join('.') || '(root)'}: ${i.message}`).join('; ');
    return invalidInput(`open_document: invalid input. ${detail}`);
  }
  if (parsed.data.allowMacros === true && parsed.data.stripMacros === true) {
    return invalidInput(
      'open_document: allowMacros and stripMacros are mutually exclusive. Retry with exactly one of {allowMacros:true} (preserve) or {stripMacros:true} (strip).'
    );
  }
  try {
    const macroOpts =
      parsed.data.allowMacros === true
        ? { allowMacros: true as const }
        : parsed.data.stripMacros === true
          ? { stripMacros: true as const }
          : undefined;
    const handle = await store.openDocument(parsed.data.path, parsed.data.sessionId, macroOpts, true, parsed.data.author);
    if (parsed.data.author !== undefined) handle.ast.settings.defaultAuthor = parsed.data.author;
    // R-6: re-run the sidecar tombstone check on the open path. The store's
    // ensureGitRepo short-circuits when .git/ exists, so a post-restart open
    // of a regenerated chain would otherwise stay silent until the next save.
    // ensureAstraGitRepo runs the check internally; advisory only, never throws.
    try {
      await ensureAstraGitRepo(handle.filePath);
    } catch {
      /* warning path must never fail the open */
    }
    let summary: unknown = null;
    try {
      if (parsed.data.summaryOnly === false) {
        summary = handle.parser.getStructuralSummary();
      } else {
        const nodes = handle.ast.sections.flatMap(section => section.nodes);
        const chartIds = nodes.filter(node => node.type === 'chart' || node.type === 'chart3d' || node.xml.getElementsByTagName('c:chart').length > 0).map(node => node.id);
        // The AST maps the same part by relationship id and by filename.
        const uniqueParts = (parts: typeof handle.ast.headers) =>
          [...new Map(Object.values(parts).map(item => [item.xml, item])).values()]
            .map(item => ({type:item.type, text:(item.text ?? '').slice(0,200)}));
        const headers = uniqueParts(handle.ast.headers);
        const footers = uniqueParts(handle.ast.footers);
        summary = {
          summaryOnly:true, palette:describeStylePalette(handle.parser),
          counts:{nodes:nodes.length, sections:handle.ast.sections.length, headers:headers.length, footers:footers.length, charts:chartIds.length},
          headers, footers, chartIds,
          hasTrackedChanges:handle.parser.countPackageRevisions() > 0,
          hint:'Pass summaryOnly:false for the full structural summary; use inspect_document for the node list.',
        };
      }
    } catch {
      summary = null;
    }
    // Audit bridge: seed the baseline commit's meta (author + ms timestamp)
    // best-effort so history entries are complete from the first read.
    try {
      const hist = await getHistory(handle.filePath);
      const head = hist[0];
      if (head && !store.getCommitMeta(head.commitId)) {
        store.recordCommitMeta(head.commitId, {
          author: typeof head.author === 'string' ? head.author : String(head.author ?? ''),
          timestampMs: Date.now(),
          opCount: 0,
          affectedNodeIds: [],
        });
      }
    } catch {
      /* buffer-style or repo-less opens simply have no baseline meta */
    }
    // Phase C-4 LRU signal: ids dropped by capacity eviction to make room.
    const evicted = store.drainLastOpenEvicted();
    // Would-be normalizations: the allowlist healing a save would apply,
    // previewed here (dry-run, nothing written) so migration operators see
    // ordering repairs at open instead of discovering them at save.
    const pendingNormalizations = readPendingNormalizations(handle);
    // Validate the file as opened, so a later save can tell errors it already had from new ones.
    const validation = await validateAtOpen(handle, parsed.data.validationTimeoutMs ?? openValidationTimeoutMs());
    const notes = packageNotes(handle.parser.getPackageReport());
    return { ok: true, sessionId: handle.sessionId, revision: handle.revision, summary, evicted, pendingNormalizations, validation, original: handle.originalInfo, ...(handle.originalWarning ? { originalWarning: handle.originalWarning } : {}), ...(notes ? { packageNotes: notes } : {}) };
  } catch (err: unknown) {
    return mcpErrorFrom(err, 'E_IO', 'Check the .docx path is readable and retry open_document.');
  }
}

/**
 * Opens the bytes of a `.docx` into a session that has no file: no history, no kept original, no path. For the worker's `open_bytes` (the Python
 * SDK), which deletes the file the bytes came through right after. Not a tool: an agent names files, not bytes.
 */
export async function handleOpenBytes(
  store: McpSessionStore,
  input: { bytes: Buffer; author?: string; stripMacros?: boolean }
): Promise<{ ok: true; sessionId: string; revision: number; validation: OpenValidationField } | McpErrorShape> {
  try {
    const handle = await store.openBuffer(input.bytes, 'memory.docx', undefined, input.stripMacros === true ? { stripMacros: true } : undefined);
    if (input.author !== undefined) handle.ast.settings.defaultAuthor = input.author;
    // The same check as at the open of a file, so a later save can tell errors the document had from new ones.
    const validation = await validateAtOpen(handle, openValidationTimeoutMs());
    return { ok: true, sessionId: handle.sessionId, revision: handle.revision, validation };
  } catch (err: unknown) {
    return mcpErrorFrom(err, 'E_VALIDATION', 'Pass the bytes of a .docx file.');
  }
}

/** The result of `inspect_document`. */
export type InspectDocumentResult = {
      ok: true;
      sessionId: string;
      revision: number;
      /** Phase C-1b: true when in-memory state holds unsaved execute_batch edits. */
      dirty: boolean;
      fidelity: string;
      palette: StylePaletteSummary;
      /** E2 (F-4): docProps/core.xml core properties (Dates as ISO strings; {} when absent). */
      metadata: Record<string, unknown>;
      /** Would-be allowlist normalizations a save would apply (dry-run preview, [] when canonical). */
      pendingNormalizations: string[];
      toonText: string;
      rowCount: number;
      totalNodes: number;
      returnedNodes: number;
      offset: number;
      limit: number;
      hasMore: boolean;
      nextOffset: number | null;
      truncated: boolean;
      /** Present when windowed: teaches search -> aroundNode zoom -> offset paging. */
      remedy?: string;
      /** Outline tier only: whole-document counts, because rowCount/totalNodes count heading rows there. */
      outline?: OutlineCounts;
      /** Outline tier with aroundNode: the heading the node resolved to (null before the first heading). */
      aroundResolvedTo?: string | null;
      /** Outline tier: why a window is empty or not centred where aroundNode pointed. */
      note?: string;
      /** The page as the file has it (paper name or Custom, size and margins in mm and in); the first section. */
      page?: PageDescription;
      /** Present only when a later section has a different page, one summary line per section counted from 1. */
      pageBySection?: Array<{ section: number; summary: string }>;
      /** Compact summary of the session style guide (absent when none attached). */
      styleGuide?: StyleGuideSummary;
      comments?: unknown;
      revisions?: unknown;
    }

export async function handleInspectDocument(
  store: McpSessionStore,
  input: unknown,
  // The stdio worker only: one answer with every row. An MCP agent reads in windows of at most 200.
  everyRow = false
): Promise<
  | InspectDocumentResult
  | McpErrorShape
> {
  const parsed = InspectDocumentSchema.safeParse(input);
  if (!parsed.success) {
    const detail = parsed.error.issues.map((i) => `${i.path.join('.') || '(root)'}: ${i.message}`).join('; ');
    return invalidInput(`inspect_document: invalid input. ${detail}`);
  }
  const { sessionId, sectionId, maxTextLength, aroundNode } = parsed.data;
  const fidelity = parsed.data.fidelity ?? 'standard';
  const offset = parsed.data.offset ?? 0;
  const limit = everyRow ? Number.MAX_SAFE_INTEGER : (parsed.data.limit ?? 50);
  const window = parsed.data.window ?? 5;
  const maxTokens = parsed.data.maxTokens;
  const reviewOffset = parsed.data.reviewOffset ?? 0;
  const reviewLimit = Math.min(parsed.data.reviewLimit ?? 50, 50);
  // FX-13: an id that selects one review record only means something with its include.
  if (parsed.data.revisionId !== undefined && !parsed.data.include?.includes('revisions')) {
    return invalidInput('inspect_document: revisionId needs include:["revisions"]. Add it, or drop revisionId.');
  }
  if (parsed.data.commentId !== undefined && !parsed.data.include?.includes('comments')) {
    return invalidInput('inspect_document: commentId needs include:["comments"]. Add it, or drop commentId.');
  }
  // Explicit windowing = a C-2 key the CALLER actually sent. Two layers:
  // (1) the wire schema above carries no .default(), so a real-wire
  // aroundNode-only call arrives without offset/limit/window; (2) a key
  // present with exactly its default value (offset 0, limit 50, window 5)
  // is treated as implicit — that is the exact SDK-parsed shape
  // ({offset:0,limit:50,window:5,...} all present + aroundNode) that the
  // old .default() schema produced over wire and that must still zoom.
  // Only a non-default offset/limit alongside aroundNode is rejected.
  const rawObj = (typeof input === 'object' && input !== null ? input : {}) as Record<string, unknown>;
  const rawOffset = rawObj['offset'];
  const rawLimit = rawObj['limit'];
  const rawWindow = rawObj['window'];
  const offsetExplicit = 'offset' in rawObj && rawOffset !== undefined && rawOffset !== 0;
  const limitExplicit = 'limit' in rawObj && rawLimit !== undefined && rawLimit !== 50;
  const windowExplicit = 'window' in rawObj && rawWindow !== undefined && rawWindow !== 5;
  const windowingRequested =
    everyRow || offsetExplicit || limitExplicit || 'aroundNode' in rawObj || windowExplicit || 'maxTokens' in rawObj;
  // aroundNode zooms to [node-w, node+w] and sets its own window — paging
  // keys would be silently discarded, so reject the combo fail-closed
  // (explicit non-default offset/limit only; default-valued keys zoom).
  if (aroundNode !== undefined && (offsetExplicit || limitExplicit)) {
    return invalidInput(
      'inspect_document: aroundNode and offset/limit are mutually exclusive. ' +
        'Use {aroundNode:"<id>", window:5} to zoom OR {offset,limit} to page, not both.'
    );
  }
  try {
    return await store.withSession(sessionId, async (handle) => {
      const read = readDocument(handle.parser, handle.ast, {
        fidelity,
        sectionId,
        maxTextLength,
        offset,
        limit,
        aroundNode,
        window,
        maxTokens,
        windowingRequested,
        include: parsed.data.include,
        reviewOffset,
        reviewLimit,
        revisionId: parsed.data.revisionId,
        commentId: parsed.data.commentId,
        label: 'inspect_document',
        toon: handle.toon,
        lead: { ok: true as const, sessionId: handle.sessionId, revision: handle.revision, dirty: store.isDirty(handle) },
        ...(handle.styleGuide !== undefined ? { styleGuide: summarizeStyleGuide(handle.styleGuide) } : {}),
      });
      return read as unknown as InspectDocumentResult;
    });
  } catch (err: unknown) {
    return mcpErrorFrom(err, 'E_SESSION', 'Call open_document first, then retry inspect_document with the returned sessionId.');
  }
}
