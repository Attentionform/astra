/**
 * Reading a document for an agent or a person: the outline as text rows, one window of it at a time, with the style palette, the page, the
 * core properties and, when asked, the comments and tracked changes. The MCP tool `inspect_document` and the command `astra inspect` both
 * read through this, so the same options give the same result.
 */
import { placeholderReport } from './placeholders';
import { listHeaderFooterParagraphs } from './operations/part-paragraphs';
import { resolveTableSelector } from './table-selector';
import type { DocumentAST } from './ast';
import type { DocxParser } from './parser';
import type { ToonGenerator } from './toon';
import { resolveSectionScope, withSectionList } from './toon';
import { countHeadings } from './heading-style';
import { computeDocStats } from './stats';
import { describePage } from './page/describe';
import type { PageDescription } from './page/describe';
import { getTemplatePalette } from './ooxml/styles';

/** The style names, brand colours and main font of a document, as the read result shows them. */
export interface StylePaletteSummary {
  availableStyles: string[];
  brandColors: string[];
  primaryFont: string;
  headingStyles?: string[];
}

export function describeStylePalette(parser: DocxParser): StylePaletteSummary {
  try {
    const rich = getTemplatePalette(parser);
    const styleIds = (rich.availableStyles || []).map((s) => s.id);
    let fallbackIds: string[] = [];
    try {
      fallbackIds = parser.getStyleIds ? parser.getStyleIds() : [];
    } catch {
      fallbackIds = [];
    }
    const allStyles = Array.from(new Set([...styleIds, ...fallbackIds]));
    return {
      availableStyles: allStyles.length > 0 ? allStyles : ['Normal'],
      brandColors: rich.brandColors && rich.brandColors.length > 0 ? rich.brandColors : [],
      primaryFont: rich.primaryFont || 'Calibri',
      headingStyles: rich.headingStyles,
    };
  } catch {
    // The palette is advice: a styles part that cannot be read gives the plain answer, not a failed read.
    let availableStyles: string[] = [];
    try {
      availableStyles = parser.getStyleIds ? parser.getStyleIds() : [];
    } catch {
      availableStyles = ['Normal'];
    }
    return { availableStyles: availableStyles.length > 0 ? availableStyles : ['Normal'], brandColors: [], primaryFont: 'Calibri', headingStyles: [] };
  }
}

/**
 * A document whose whole text fits in this many tokens is returned in full when no window was asked for. A larger one is returned as the
 * first window of about 50 nodes, with the navigation advice in `remedy`.
 */
export const INSPECT_FULL_TOON_TOKEN_THRESHOLD = 2000;

/** What the `outline` tier counts, over the whole document: rows of that tier are headings only. */
export interface OutlineCounts {
  /** Headings in the document (all of them, whatever `sectionId`, `offset` or `limit` selected). */
  headings: number;
  nodes: number;
  tables: number;
  images: number;
  words: number;
}

/** The pending normalizations that a save would apply (a dry-run preview that never fails the read). */
export function readPendingNormalizations(handle: { parser?: { getPendingNormalizations?: () => string[] } }): string[] {
  try {
    const list = handle.parser?.getPendingNormalizations?.();
    return Array.isArray(list) ? list.filter((v): v is string => typeof v === 'string') : [];
  } catch {
    return [];
  }
}

/**
 * The page of the document as the file has it: the paper name (or `Custom`), the size and the margins in millimetres and inches.
 * `page` is the first section; `pageBySection` is added only when a later section differs, with its section number counted from 1.
 */
function pageOf(ast: DocumentAST): { page?: PageDescription; pageBySection?: Array<{ section: number; summary: string }> } {
  const described = ast.sections.map((s) => describePage(s.pageSetup));
  const first = described[0];
  if (!first) return {};
  const differs = described.some((d) => d !== null && d.summary !== first.summary);
  return {
    page: first,
    ...(differs ? { pageBySection: described.map((d, i) => ({ section: i + 1, summary: d?.summary ?? 'no page size' })) } : {}),
  };
}

function outlineCountsOf(ast: DocumentAST): OutlineCounts {
  const stats = computeDocStats(ast);
  let nodes = 0;
  for (const sec of ast.sections) nodes += sec.nodes.length;
  return { headings: countHeadings(ast), nodes, tables: stats.tables + stats.callouts, images: stats.images, words: stats.words };
}

export interface ReadDocumentOptions {
  fidelity?: 'outline' | 'compact' | 'standard' | 'full';
  sectionId?: string;
  maxTextLength?: number;
  /** Where the window starts (default 0), and how many nodes it holds (default 50). Not with `aroundNode`. */
  offset?: number;
  limit?: number;
  /** Zoom to the nodes around this id, `window` (default 5) on each side. */
  aroundNode?: string;
  /** Mark the nth table of the body with `[table:n]` (the command line does, for people). */
  tableNumbers?: boolean;
  window?: number;
  /** Cut the window on a whole row when its text is larger than this many tokens. */
  maxTokens?: number;
  /**
   * True when the caller asked for a window (any of offset, limit, window, aroundNode or maxTokens). Without it, a small document is returned
   * whole. The caller says so because a default value that was sent is not the same as one that was left out.
   */
  windowingRequested?: boolean;
  include?: ReadonlyArray<'comments' | 'revisions' | 'placeholders'>;
  reviewOffset?: number;
  reviewLimit?: number;
  /** One tracked change or comment thread, instead of a page of them. Needs the matching `include`. */
  revisionId?: number;
  commentId?: number;
  /** The tool name in messages (`inspect_document` for MCP, `inspect` for the command line). */
  label?: string;
  /** Write the remedies as command-line flags (`--around <id>`) instead of tool arguments (`{aroundNode:"<id>"}`). */
  cli?: boolean;
  /** Fields that come first in the result (the MCP session fields). */
  lead?: Record<string, unknown>;
  /** The summary of the style guide, placed after the page fields. */
  styleGuide?: unknown;
  /** Whether the file has unsaved edits; the MCP result carries it in `lead`. */
  toon: ToonGenerator;
}

const fail = (message: string, remedy?: string): Error => Object.assign(new Error(message), { code: 'E_VALIDATION', ...(remedy !== undefined ? { remedy } : {}) });

/** Reads a window of the document. It throws an error with `code` E_VALIDATION and a `remedy` for a bad option. */
export function readDocument(parser: DocxParser, ast: DocumentAST, options: ReadDocumentOptions): Record<string, unknown> & { toonText: string; totalNodes: number; returnedNodes: number } {
  const label = options.label ?? 'inspect_document';
  const toon = options.toon;
  const fidelity = options.fidelity ?? 'standard';
  const { sectionId, maxTextLength, maxTokens, tableNumbers } = options;
  const aroundNode = options.aroundNode === undefined ? undefined : resolveTableSelector(ast, options.aroundNode);
  const offset = options.offset ?? 0;
  const limit = options.limit ?? 50;
  const window = options.window ?? 5;
  const reviewOffset = options.reviewOffset ?? 0;
  const reviewLimit = Math.min(options.reviewLimit ?? 50, 50);
  const windowingRequested = options.windowingRequested ?? false;
  const lead = options.lead ?? {};
  const cli = options.cli === true;

  const review: { comments?: unknown; revisions?: unknown } = {};
  if (options.include?.includes('revisions')) {
    review.revisions = options.revisionId !== undefined ? parser.readPackageRevision(options.revisionId) : parser.listPackageRevisions(reviewOffset, reviewLimit);
  }
  if (options.include?.includes('comments')) {
    const all = parser.listPackageComments();
    if (options.commentId !== undefined) {
      const comment = all.find((c) => c.id === options.commentId);
      if (!comment) throw fail(`Comment ${options.commentId} was not found. Remedy: list the comments with inspect_document include: ["comments"].`);
      const thread = [comment];
      for (let i = 0; i < thread.length; i++) for (const child of all.filter((c) => c.paraIdParent === thread[i].paraId)) if (!thread.includes(child)) thread.push(child);
      review.comments = { thread };
    } else {
      const page = all.slice(reviewOffset, reviewOffset + reviewLimit);
      review.comments = {
        comments: page.map((c) => ({ ...c, text: c.text.slice(0, 200), textLength: c.text.length })),
        total: all.length,
        ...(reviewOffset + page.length < all.length ? { nextOffset: reviewOffset + page.length } : {}),
      };
    }
  }

  let table;
  try {
    table = toon.toon(ast, { fidelity, sectionId, maxTextLength, tableNumbers });
  } catch (err: unknown) {
    throw fail(
      err instanceof Error ? err.message : String(err),
      fidelity === 'full' && !sectionId
        ? cli
          ? 'Full fidelity is section-scoped: retry with --fidelity full --section <sectionId> or use --fidelity standard.'
          : 'Full fidelity is section-scoped: retry with {fidelity:"full",sectionId:"<sectionId>"} or use fidelity standard.'
        : cli
          ? 'Read the ids again with astra inspect and retry.'
          : `Re-read ids via ${label}({fidelity:"standard"}) and retry.`,
    );
  }
  const palette = describeStylePalette(parser);
  const metadata: Record<string, unknown> = {};
  try {
    for (const [k, v] of Object.entries(ast.metadata ?? {})) metadata[k] = v instanceof Date ? v.toISOString() : v;
  } catch {
    /* the core properties are advice: the read does not fail on them */
  }
  const totalNodes = table.rows.length;
  // The command line lists the section ids under its rows; the other callers get them with the text.
  const listed = (text: string): string => (options.cli ? text : withSectionList(text, ast.sections));
  let fullText = '';
  try {
    fullText = listed(toon.renderToonText(table));
  } catch (err: unknown) {
    throw fail(`${label}: TOON render failed: ${err instanceof Error ? err.message : String(err)}`, `Retry ${label} with fidelity standard and a smaller maxTextLength.`);
  }
  const headersAndFooters = listHeaderFooterParagraphs(ast, parser);
  const placeholders = placeholderReport(parser, ast, options.include?.includes('placeholders') === true);
  const head = { ...lead, fidelity, palette, metadata, ...(headersAndFooters.length > 0 ? { headersAndFooters } : {}), ...(placeholders ? { placeholders } : {}), ...review, pendingNormalizations: readPendingNormalizations({ parser }), ...pageOf(ast), ...(options.styleGuide !== undefined ? { styleGuide: options.styleGuide } : {}) };

  if (!windowingRequested && toon.estimateTokens(fullText) <= INSPECT_FULL_TOON_TOKEN_THRESHOLD) {
    return {
      ...head,
      toonText: fullText,
      ...(fidelity === 'outline' ? { outline: outlineCountsOf(ast) } : {}),
      rowCount: totalNodes,
      totalNodes,
      returnedNodes: totalNodes,
      offset: 0,
      limit: Math.min(totalNodes, 200),
      hasMore: false,
      nextOffset: null,
      truncated: false,
    };
  }

  // Windowed: offset and limit first, then the maxTokens cut.
  let start: number;
  let end: number;
  let effectiveLimit = limit;
  let aroundResolvedTo: string | null | undefined;
  let note: string | undefined;
  if (aroundNode !== undefined) {
    let idx = table.rows.findIndex((r) => r.id === aroundNode);
    if (idx < 0 && fidelity === 'outline') {
      // Outline rows are headings only: a body node resolves to the heading above it, inside the scope.
      const scoped = sectionId ? resolveSectionScope(ast.sections, sectionId) : ast.sections;
      const order = scoped.flatMap((sec) => sec.nodes.map((n) => n.id));
      const at = order.indexOf(aroundNode);
      if (at < 0) {
        if (ast.sections.some((sec) => sec.nodes.some((n) => n.id === aroundNode))) {
          throw fail(`${label}: aroundNode "${aroundNode}" is not in section "${sectionId}".`, cli ? 'Drop --section, or pass a node id that belongs to that section.' : 'Drop sectionId, or pass a node id that belongs to that section.');
        }
      } else {
        const headingIds = new Set(table.rows.map((r) => r.id));
        let above = -1;
        for (let k = at; k >= 0 && above < 0; k--) if (headingIds.has(order[k])) above = k;
        if (above >= 0) {
          idx = table.rows.findIndex((r) => r.id === order[above]);
          aroundResolvedTo = order[above];
          note = `Node ${aroundNode} is not a heading; showing the heading above it (${order[above]}).`;
        } else {
          aroundResolvedTo = null;
          note =
            totalNodes === 0
              ? `No headings${sectionId ? ' in this scope' : ' in the document'}; the outline is empty.`
              : `Node ${aroundNode} has no heading above it${sectionId ? ' in this scope' : ''}; showing the first headings.`;
          idx = 0;
        }
      }
    }
    if (idx < 0) {
      throw fail(
        `${label}: aroundNode "${aroundNode}" not found (${totalNodes} ${fidelity === 'outline' ? 'headings' : 'nodes'} in scope).`,
        cli
          ? 'Find a valid node id with astra search <docx> <text>, then retry with --around <id> --window 5.'
          : `Call search_content to find a valid target node id, then retry ${label} with {aroundNode:"<id>", window:5}.`,
      );
    }
    start = Math.max(0, idx - window);
    end = Math.min(totalNodes, idx + window + 1);
    if (aroundResolvedTo === null) {
      start = 0;
      end = Math.min(totalNodes, window * 2 + 1);
    }
    effectiveLimit = end - start;
  } else {
    if (offset >= totalNodes && totalNodes > 0) {
      throw fail(`${label}: offset ${offset} is beyond totalNodes ${totalNodes}.`, cli
          ? `Page within range: retry with --offset <${totalNodes} --limit ${limit}, or follow the nextOffset of the previous window.`
          : `Page within range: retry with {offset:<${totalNodes}, limit:${limit}} or follow nextOffset from the previous window.`);
    }
    start = Math.min(offset, totalNodes);
    end = Math.min(totalNodes, start + limit);
  }
  let sliced = table.rows.slice(start, end);

  // maxTokens: shrink on a whole-row boundary, so the text is never cut in the middle of a row. The cut is always reported.
  let truncated = false;
  if (maxTokens !== undefined && sliced.length > 0) {
    const renderRows = (n: number): string => toon.renderToonText({ headers: table.headers, rows: sliced.slice(0, n), fidelity: 'lossy', tier: table.tier });
    if (toon.estimateTokens(renderRows(sliced.length)) > maxTokens) {
      // The largest prefix that fits; at least one row stays, so the reader sees the head of the window and the truncation flags.
      let lo = 1;
      let hi = sliced.length - 1;
      let best = 0;
      while (lo <= hi) {
        const mid = (lo + hi) >> 1;
        if (toon.estimateTokens(renderRows(mid)) <= maxTokens) {
          best = mid;
          lo = mid + 1;
        } else {
          hi = mid - 1;
        }
      }
      if (best < 1) best = 1;
      if (best < sliced.length) {
        sliced = sliced.slice(0, best);
        truncated = true;
      }
    }
    // One row that is over the budget on its own is kept, and flagged.
    if (sliced.length >= 1 && toon.estimateTokens(renderRows(sliced.length)) > maxTokens) truncated = true;
  }

  const returnedNodes = sliced.length;
  const hasMore = start + returnedNodes < totalNodes;
  const toonText = listed(toon.renderToonText({ headers: table.headers, rows: sliced, fidelity: 'lossy', tier: table.tier }));
  const out: Record<string, unknown> & { toonText: string; totalNodes: number; returnedNodes: number } = {
    ...head,
    toonText,
    ...(fidelity === 'outline' ? { outline: outlineCountsOf(ast) } : {}),
    rowCount: returnedNodes,
    totalNodes,
    returnedNodes,
    offset: start,
    limit: effectiveLimit,
    hasMore,
    nextOffset: hasMore ? start + returnedNodes : null,
    truncated,
  };
  if (aroundResolvedTo !== undefined) out.aroundResolvedTo = aroundResolvedTo;
  if (note !== undefined) out.note = note;
  if (hasMore || truncated) {
    out.remedy =
      `Large document: showing ${returnedNodes}/${totalNodes} TOON nodes` +
      `${truncated ? ` (cut to fit maxTokens ${maxTokens})` : ''}. ` +
      'Navigate: 1) search_content to find a target node id, ' +
      `2) ${label} {aroundNode:"<id>", window:5} to zoom, ` +
      `3) page with {offset:${hasMore ? start + returnedNodes : start}, limit:${effectiveLimit}} to continue.`;
  }
  return out;
}
