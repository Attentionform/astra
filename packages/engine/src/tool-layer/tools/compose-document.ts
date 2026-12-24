import * as fs from 'fs';
import { splitAtRemedy } from '../../errors';
import { onlyRootsScoped } from '../../sandbox/extra-roots';
import { serverOfficeVersion } from '../lib/mcp/validation-target';
import * as path from 'path';
import { z } from 'zod';
import type { PlaceholderHit } from '../../placeholders';
import { composeDocument, getEngineErrorCode, resolveStyleGuide, type EngineErrorCode, type ResolvedStyleGuide, type StyleGuideConfig } from '../../internal';
import { compileMarkdown, hasUriScheme, isFileGuideRef, cloneAST, refreshAstInPlace, revisionsRemedy, summarizeStyleGuide, validateComposedOperations, nextComposeIdPrefix, type StyleGuideSummary } from '../../internal';
import {
  canonicalizeForMcp,
  describeAllowedFolders,
  getMcpAllowedRoots,
  soleNamedRoot,
  type DocHandle,
  type McpSessionStore,
} from '../lib/session-store';
import {
  attributeCreatedIds,
  countPendingRevisionsInParser,
  mergeNormalized,
  readEngineNormalized,
  readParserNormalizations,
  rewritePhantomMcpToolNames,
  sanitizeMcpClientMessage,
  type BatchOpCreatedIds,
} from '../lib/mcp-tool-adapter';
import { expandHomePath } from '../../sandbox/paths';
import { pathsForModel } from '../lib/mcp/errors';

/** Upper bound on the Markdown source per call (chars). Larger sources should be split by the caller. */
export const COMPOSE_MARKDOWN_MAX = 500000;
/** Validation errors carried on the success envelope (bounded, first errors only). */
const COMPOSE_VALIDATION_ERRORS_MAX = 3;

/** True for refs carrying a URI scheme (`https://…`, `data:…`) — never a local guide. */
function hasGuideScheme(ref: string): boolean {
  return hasUriScheme(ref.trim());
}

function guideSandboxError(message: string, remedy: string): Error & { code: string; remedy: string } {
  return Object.assign(new Error(message), { code: 'E_SANDBOX', remedy });
}

export interface McpGuideJail {
  /**
   * Explicit jail directory (already validated against the MCP roots, e.g.
   * the batch/compose `allowedDir`). Wins over the session anchor.
   */
  allowedDir?: string;
  /**
   * Session filesystem anchor (absolute open-document path): file guide
   * refs resolve under its directory (same trust as batch image reads).
   */
  sessionFilePath?: string;
  /** What to tell the caller when a guide file is named but there is no folder to read it from. Each tool names its own parameter. */
  inMemoryRemedy?: string;
}

/**
 * Resolves a `styleGuide` ref under the MCP jail. Named guides resolve to
 * bundled files (unknown names fail closed E_VALIDATION naming the
 * available set); file refs resolve under the explicit `allowedDir` else
 * the session anchor directory; remote URLs fail closed. A file-backed ref
 * with no anchor (in-memory session, no allowedDir) fails E_SANDBOX —
 * same rule as batch image `filePath` (never silently cwd-anchored).
 */
export function resolveMcpStyleGuide(ref: string, jail?: McpGuideJail): ResolvedStyleGuide {
  const trimmed = typeof ref === 'string' ? ref.trim() : '';
  let anchor: string | undefined;
  if (jail?.allowedDir !== undefined) {
    anchor = jail.allowedDir;
  } else if (jail?.sessionFilePath !== undefined && path.isAbsolute(jail.sessionFilePath)) {
    // An agent's document may have been handed over by its host from another folder: a guide beside it is not the agent's to read.
    anchor = onlyRootsScoped() && !hasGuideScheme(trimmed) && isFileGuideRef(trimmed)
      ? assertPathAllowed(path.dirname(jail.sessionFilePath), getMcpAllowedRoots())
      : canonicalizeForMcp(path.resolve(path.dirname(jail.sessionFilePath)));
  }
  if (anchor === undefined && !hasGuideScheme(trimmed) && isFileGuideRef(trimmed)) {
    throw guideSandboxError(
      `style guide '${trimmed}' is a file path but the session has no filesystem anchor (in-memory document).`,
      jail?.inMemoryRemedy ?? 'pass allowedDir pointing at the folder holding the guide file and retry.'
    );
  }
  // Remote URLs route through the engine resolver (fail-closed E_VALIDATION
  // with a download-into-workspace remedy); named guides resolve bundled;
  // file refs stay jailed under the anchor above.
  return resolveStyleGuide(trimmed, anchor !== undefined ? { allowedDir: anchor } : undefined);
}

/**
 * Attaches a resolved guide to a session (persists for the session,
 * mirrored onto the session engine so later batches inherit it).
 */
export function attachSessionStyleGuide(
  handle: DocHandle,
  ref: string,
  resolved: ResolvedStyleGuide
): StyleGuideConfig {
  handle.styleGuide = resolved.config;
  handle.styleGuideRef = ref.trim();
  handle.engine.setStyleGuide(resolved.config);
  return resolved.config;
}

export const ComposeDocumentSchema = z
  .object({
    sessionId: z.string().min(1).max(128),
    markdown: z.string().min(1).max(COMPOSE_MARKDOWN_MAX),
    allowedDir: z.string().min(1).max(1024).optional(),
    // Style guide attach (bundled name or guide file path). Persists for
    // the session and skins this compose; batches inherit it afterwards.
    // Empty is rejected in the handler with a detach hint — no min(1) here
    // on purpose so the hint (not a bare schema error) reaches the caller.
    styleGuide: z.string().max(1024).optional(),
    // Read $...$ as inline math (off by default: prices and shell text can look like math).
    dollarMath: z.boolean().optional(),
    // Placement of a later compose: a node id, start or end. Absent = append after the last node.
    anchor: z.string().min(1).max(256).optional(),
    // Side of anchor the first block goes on (default after). Needs anchor.
    position: z.enum(['before', 'after']).optional(),
    // "replace" removes the sample body of a built-in template even when a person edited it.
    body: z.enum(['replace']).optional(),
  })
  .strict();

export type ComposeDocumentInput = z.infer<typeof ComposeDocumentSchema>;

export const COMPOSE_DOCUMENT_DESCRIPTION =
  'Compose a Markdown string into the open document: appended after the existing content, or at anchor (a node id, start or end) with position before|after. ' +
  'Several compose calls can build one document. The compose is atomic: when it fails, the document stays as it was. ' +
  'Supported: # to ###### headings (real Heading 1-6), paragraphs (single newlines join with a space), bullet and ordered lists with real numbering, nested too, task lists (check boxes), the inline tags <br> <sub> <sup> <u>, GitHub tables with a header separator row (header shaded and repeated), --- dividers, ' +
  'fenced or indented code blocks, [^label] footnotes, inline **bold**, *italic*, `code` and [text](url) with real hyperlinks, `> quote` blocks (Quote style; blank > lines start a paragraph; > > nests up to 3 levels; a table, heading or image inside fails), ' +
  '[!NOTE]-style alerts (callouts), and standalone images or charts ![alt](path) read from allowedDir (the folder that holds them; without it, or with a remote URL, they fail; a data URL works). ' +
  'Anything else fails with E_VALIDATION, a 1-based line number and nothing written: any other raw HTML, custom styles, nested tables. ' +
  'Math: $$...$$ or \\[...\\] blocks become display equations (top level only), \\(...\\) inline math (one line, up to 500 characters; not in links); {#eq:name} after a block, {#fig:name} after an image (and {width=4in}, a length, a percentage, text or page), "Table: text {#tab:name}" by a table and {#sec:name} after a heading label them, @eq:name (@fig: @tab: @sec: @fn: @page:, [@..] in brackets) cites them; dollarMath:true also reads $...$ (off by default: prices and shell text look like math). ' +
  'There is no template option: the template is chosen when the document is created, with new_document template. ' +
  'On a built-in template the Markdown replaces the untouched placeholder body (a leading plain # heading fills the title, and the other headings move up a level: ## gives Heading 1); otherwise it is appended with a TEMPLATE_* warning; body:"replace" removes a sample body that a person edited. sampleBody says which happened. Placeholders left (cover fields such as [Date]) come back as placeholdersRemaining [{text,target}]: fill each with replace {target, find:text}. ' +
  'Front matter fills the cover: a block of name: value lines between --- lines at the top, with title, subtitle, client, author, date or any placeholder name; a name with no placeholder comes back in warnings; with a title there, a # heading stays a heading. ' +
  'An italic-only line right under the opening # title becomes the Subtitle. An empty or template dc:title is set from the first Title or Heading 1 (titleSetFrom). Citation numbers restart in each compose. ' +
  'styleGuide (bundled name or .md path) replaces the session guide for later batches and cannot be removed (open a new session to work without one). Without a guide the built-in `default` look applies; "legacy" gives the grey table header for this call only. ' +
  'Returns {ok:true,opCount,appliedCount,revision,createdNodeIds,results,validation:{valid,errorCount,errors}}: createdNodeIds are the ids of the new blocks in document order, usable as anchors, and the same after save and reopen. It clears the redo stack (redoCleared). ' +
  'Example {"sessionId":"sess_abc","markdown":"# Plan\\n\\n- a\\n- b\\n"}. Workflow: open_document or new_document -> compose_document -> save_document.';

type ComposeDocumentOk = {
  ok: true;
  sessionId: string;
  /** Operations the source compiled to (before chunking). */
  opCount: number;
  appliedCount: number;
  revision: number;
  /** True when the in-memory session differs from the last saved file (always true after a compose). */
  dirty: boolean;
  /** New node ids created by this compose, in post-compose document order. */
  createdNodeIds: string[];
  /** Set on a document made from a built-in template: whether its sample body was replaced or the content was appended after it. */
  sampleBody?: 'replaced' | 'appended';
  /** Set when dc:title was a template placeholder and is now written from the content: where it came from. */
  titleSetFrom?: string;
  /**
   * The placeholders still in the document, such as the `[Client or audience]` of a template's cover: fill each with execute_batch
   * `replace`, its `target` and `find` set to its `text`. Absent when there is none.
   */
  placeholdersRemaining?: PlaceholderHit[];
  /** Per-op attribution (same rule as execute_batch: exact id claims, remainder best-effort). */
  results: BatchOpCreatedIds[];
  /** Read-only post-compose OOXML verdict (proof the composed package validates; save re-gates before writing). */
  validation: {
    valid: boolean;
    errorCount: number;
    errors: Array<{ description: string; xPath?: string }>;
  };
  skippedIds: string[];
  warnings: string[];
  revisionsPending: number;
  revisionsRemedy?: string;
  possiblyStaleBodyRefs: { nodeId: string; preview: string }[];
  normalized: string[];
  /** True only when this compose dropped a non-empty redo stack (absent otherwise). */
  redoCleared?: boolean;
  /** Names the dropped redo depth (present only when redoCleared). */
  redoClearedWarning?: string;
  /** Compact summary of the guide this compose attached (absent when none attached). */
  styleGuide?: StyleGuideSummary;
  /** Parser diagnostics of the attached guide (present only when this compose attached one). */
  styleGuideWarnings?: string[];
  /** The guide sections that took the built-in defaults because the guide leaves them out (present only when this compose attached a guide). */
  styleGuideDefaultsUsed?: string[];
};

type ComposeDocumentErr = {
  ok: false;
  code: EngineErrorCode;
  message: string;
  remedy: string;
};

function composeError(
  code: ComposeDocumentErr['code'],
  message: string,
  remedy: string
): ComposeDocumentErr {
  return {
    ok: false,
    code,
    message: rewritePhantomMcpToolNames(pathsForModel(message)),
    remedy: rewritePhantomMcpToolNames(pathsForModel(remedy)),
  };
}

/**
 * Q0b-gap: pure mapper for compose-stage failures (exported for the E-code
 * contract test). Every engine code survives verbatim via the shared
 * getEngineErrorCode table; E_VALIDATION stays the fallback for uncoded
 * failures. Previously E_LIMIT/E_SECURITY/E_DEPENDENCY/E_AUTH collapsed to
 * E_VALIDATION via the local KNOWN_COMPOSE_CODES allowlist.
 */
export function composeErrorFrom(
  err: unknown,
  fallbackRemedy: string
): ComposeDocumentErr {
  const resolved: EngineErrorCode = getEngineErrorCode(err) ?? 'E_VALIDATION';
  const rawMessage = err instanceof Error ? err.message : String(err);
  // A remedy written into the message, as the formula converter and the compiler do, says more than any other.
  const written = splitAtRemedy(rawMessage);
  const own = (err as { remedy?: unknown } | null)?.remedy;
  const remedy = written.remedy ?? (typeof own === 'string' && own !== '' ? own : fallbackRemedy);
  return composeError(resolved, sanitizeMcpClientMessage(written.words), remedy);
}

/** Live node ids in document order (single AST walk; same shape the batch path diffs). */
function liveNodeIdsInOrder(ast: {
  sections: Array<{ nodes: Array<{ id: string }> }>;
}): string[] {
  const out: string[] = [];
  try {
    for (const sec of ast.sections ?? []) {
      for (const n of sec.nodes ?? []) {
        if (typeof n.id === 'string' && n.id) out.push(n.id);
      }
    }
  } catch {
    /* best-effort: return what was collected */
  }
  return out;
}

/**
 * Jail check for the asset directory: the resolved canonical location must
 * sit inside one of the workspace roots. Returns the canonical absolute path.
 * Throws E_SANDBOX (with remedy) when the directory escapes the roots.
 */
export function assertPathAllowed(allowedDir: string, roots: string[]): string {
  if (typeof allowedDir !== 'string' || !allowedDir.trim()) {
    throw Object.assign(new Error('allowedDir must be a non-empty string'), {
      code: 'E_SANDBOX',
      remedy: 'Point allowedDir at the folder holding the referenced files.',
    });
  }
  if (allowedDir.includes('\0') || /%00/i.test(allowedDir)) {
    throw Object.assign(new Error('allowedDir path contains a null byte'), {
      code: 'E_SANDBOX',
      remedy: 'Remove null bytes from the path and retry.',
    });
  }
  if (allowedDir.includes('\n') || allowedDir.includes('\r')) {
    throw Object.assign(new Error('allowedDir path contains forbidden line break'), {
      code: 'E_SANDBOX',
      remedy: 'Remove line breaks from the path and retry.',
    });
  }
  const trimmed = expandHomePath(allowedDir.trim());
  const segments = trimmed.split(/[\\/]/);
  if (segments.includes('..')) {
    throw Object.assign(new Error('allowedDir contains forbidden ".." traversal'), {
      code: 'E_SANDBOX',
      remedy: `Use a folder ${describeAllowedFolders()}.`,
    });
  }
  const resolved = path.resolve(trimmed);
  const canonical = canonicalizeForMcp(resolved);
  const inside = roots.some((root) => {
    let canonicalRoot = root;
    try {
      canonicalRoot = fs.realpathSync(root);
    } catch {
      /* root may not exist — use lexical form */
    }
    const normC = path.normalize(canonical);
    const normR = path.normalize(canonicalRoot);
    if (process.platform === 'win32') {
      const lc = normC.toLowerCase();
      const lr = normR.toLowerCase();
      return lc === lr || lc.startsWith(lr + path.sep.toLowerCase());
    }
    return normC === normR || normC.startsWith(normR + path.sep);
  });
  if (!inside) {
    throw Object.assign(
      new Error(`allowedDir is outside the allowed directories (${roots.join(', ')})`),
      {
        code: 'E_SANDBOX',
        remedy: `Point allowedDir at a folder ${describeAllowedFolders()}.`,
      }
    );
  }
  return canonical;
}

/**
 * Compile Markdown and apply it to an open session through the engine compose
 * path. The compile is pure (runs before the session lock, so input errors
 * write nothing and touch no session); execution delegates to
 * `composeDocument` on the session parser (chunked at the engine op cap with
 * template-seed check, then inline-span run splitting), so the strict schema
 * gate, quotas, structural checks and per-chunk atomic rollback all apply
 * exactly as they do for execute_batch, plus spans. Never throws — every
 * failure maps to {ok:false,code,remedy}.
 */
export async function handleComposeDocument(
  store: McpSessionStore,
  rawArgs: unknown
): Promise<ComposeDocumentOk | ComposeDocumentErr> {
  if (typeof rawArgs === 'object' && rawArgs !== null && 'template' in rawArgs) {
    return composeError(
      'E_VALIDATION',
      'compose_document: there is no template option: the template is chosen when the document is created.',
      'Leave template out and compose into this document. To start from a template, call new_document with template (a built-in name or a Word file) and compose into the session it opens.'
    );
  }
  const parsed = ComposeDocumentSchema.safeParse(rawArgs);
  if (!parsed.success) {
    const detail = parsed.error.issues.map((i) => `${i.path.join('.') || '(root)'}: ${i.message}`).join('; ');
    return composeError(
      'E_VALIDATION',
      `compose_document: invalid input. ${detail}`,
      'Retry with {"sessionId":"<id from open_document>","markdown":"# Title\\n\\nBody text\\n"} (markdown 1..500000 chars; optional allowedDir for image/chart refs).'
    );
  }

  let allowedDir = parsed.data.allowedDir;
  // A document with no file yet and pictures or charts to read: the server's one folder, when it was given exactly one.
  const sole = soleNamedRoot();
  if (allowedDir === undefined && sole !== undefined && parsed.data.markdown.includes('![')) {
    const inMemory = await store.withSession(parsed.data.sessionId, async (handle) => !path.isAbsolute(handle.filePath)).catch(() => false);
    if (inMemory) allowedDir = sole;
  }

  // Jail gate before any compile or asset read: an allowedDir outside the
  // workspace roots fails closed here, even for sources without asset refs.
  // The canonical path is propagated to compile and compose below so the
  // engine never re-resolves a non-canonical alias.
  let canonicalAllowedDir: string | undefined;
  if (allowedDir !== undefined) {
    try {
      canonicalAllowedDir = assertPathAllowed(allowedDir, getMcpAllowedRoots());
    } catch (err: unknown) {
      return composeErrorFrom(
        err,
        `Point allowedDir at a folder ${describeAllowedFolders()}.`
      );
    }
  }

  // Pure compile before the session lock: input errors (E_VALIDATION with a
  // 1-based line number) throw here, before any batch runs, so zero writes.
  // Asset refs resolve against allowedDir here exactly as they will inside
  // the compose call below (same options, deterministic output).
  // Schema-level input errors (including empty markdown rejected by the
  // min(1) gate) return E_VALIDATION here before the jail gate above runs
  // for a missing allowedDir; a present allowedDir is always jailed first.
  let operations: ReturnType<typeof compileMarkdown>;
  try {
    operations = compileMarkdown(parsed.data.markdown, {
      ...(canonicalAllowedDir !== undefined ? { allowedDir: canonicalAllowedDir } : {}),
      ...(parsed.data.dollarMath ? { dollarMath: true } : {}),
    });
  } catch (err: unknown) {
    return composeErrorFrom(
      err,
      'Fix the flagged Markdown block (line-numbered) and retry compose_document.'
    );
  }
  try {
    validateComposedOperations(operations);
  } catch (err: unknown) {
    return composeErrorFrom(
      err,
      'The compiled operations failed the schema gate; simplify the Markdown and retry compose_document.'
    );
  }

  const shadowsOf = (ops: ReturnType<typeof compileMarkdown>) => {
    const list = ops as unknown as Array<Record<string, unknown>>;
    const targets: string[] = [];
    for (const o of list) {
      const t = o['target'];
      if (typeof t === 'string' && t) targets.push(t);
      else if (Array.isArray(t)) {
        for (const v of t) if (typeof v === 'string' && v) targets.push(v);
      }
    }
    return { actions: list.map((o) => String(o?.['action'] ?? '')), targets };
  };
  let { actions: opActions, targets: opTargets } = shadowsOf(operations);

  try {
    return await store.withSession(parsed.data.sessionId, async (handle) => {
      const beforeIds = new Set<string>(liveNodeIdsInOrder(handle.ast));

      // Guide attach (persists for the session, skins this compose): an
      // explicit styleGuide resolves under the compose jail (explicit
      // allowedDir else the session anchor) and replaces the session guide;
      // omitted inherits whatever the session already carries. Unknown
      // names, jail escapes, and remote URLs fail closed before any write.
      // Empty (including whitespace-only) means "detach", which does not
      // exist — hint the new-session remedy instead of a bare schema error.
      let attachedWarnings: string[] | undefined;
      let attachedDefaults: string[] = [];
      let attachedSummary: StyleGuideSummary | undefined;
      let legacyLook = false;
      if (parsed.data.styleGuide !== undefined) {
        if (parsed.data.styleGuide.trim() === '') {
          throw Object.assign(
            new Error(
              'compose_document: styleGuide is empty: guides cannot be detached — open a new session to work without a guide.'
            ),
            {
              code: 'E_VALIDATION',
              remedy: 'Omit styleGuide to inherit the session guide, or open a new session for guide-free composition.',
            }
          );
        }
        if (parsed.data.styleGuide.trim().toLowerCase() === 'legacy') {
          // Compose-only: the old unskinned look for this call; the session guide is left as it was.
          legacyLook = true;
        } else {
          const resolved = resolveMcpStyleGuide(parsed.data.styleGuide, {
            ...(canonicalAllowedDir !== undefined ? { allowedDir: canonicalAllowedDir } : {}),
            sessionFilePath: handle.filePath,
          });
          attachSessionStyleGuide(handle, parsed.data.styleGuide, resolved);
          attachedWarnings = [...resolved.warnings];
          attachedDefaults = [...resolved.defaultsUsed];
          attachedSummary = summarizeStyleGuide(resolved.config);
        }
      }
      const sessionGuide = legacyLook ? 'legacy' : handle.styleGuide;
      // A later compose of the session mints md2_..., md3_... ids so they never collide with an earlier one.
      const idPrefix = nextComposeIdPrefix(handle.ast);
      // Single compose call: template-seed check, chunked batches at the
      // engine op cap, then inline-span run splitting. Throws on input
      // errors (line-numbered, before any write); returns a failing
      // aggregate on runtime batch errors.
      // What runs is what the results and the audit count: the pre-compile above knows nothing of a template's title slot,
      // of the session guide or of the ids of a later compose.
      // Compose changes the parser's elements in place; the copy tells afterwards which blocks it changed.
      const earlier = cloneAST(handle.ast);
      const aggregate = await composeDocument(handle.parser, parsed.data.markdown, {
        onOperations: (ran) => {
          ({ actions: opActions, targets: opTargets } = shadowsOf(ran));
        },
        ...(canonicalAllowedDir !== undefined ? { allowedDir: canonicalAllowedDir } : {}),
        ...(sessionGuide !== undefined ? { styleGuide: sessionGuide } : {}),
        ...(parsed.data.dollarMath ? { dollarMath: true } : {}),
        idPrefix,
        ...(parsed.data.anchor !== undefined ? { anchor: parsed.data.anchor } : {}),
        ...(parsed.data.position !== undefined ? { position: parsed.data.position } : {}),
        ...(parsed.data.body !== undefined ? { body: parsed.data.body } : {}),
      });

      if (!aggregate.success) {
        const first = aggregate.errors[0];
        const rawMessage = String(first?.error ?? 'Compose failed.').slice(0, 2000);
        try {
          const logged = process.env.ASTRA_DEBUG ? rawMessage : rawMessage.split('\n')[0];
          console.error(`[mcp compose_document] E_VALIDATION: ${logged.slice(0, 2000)}`);
        } catch {
          /* stderr-only, never throws */
        }
        // The remedy that the failed operation wrote itself says more than the hint made from its message.
        const hint = [first?.remedy, first?.hint].find((text): text is string => typeof text === 'string' && text !== '');
        throw Object.assign(new Error(`compose_document failed: ${sanitizeMcpClientMessage(rawMessage)}`), {
          code: 'E_VALIDATION',
          remedy:
            hint ?? 'Re-read ids via inspect_document and retry compose_document with the full Markdown source in one call.',
        });
      }

      // composeDocument works on a fresh AST from the parser, so refresh the
      // session handle in place (same object the session engine holds) before
      // diffing ids or serving later reads.
      await refreshAstInPlace(handle.ast, handle.parser, { earlier });

      const appliedCount = aggregate.appliedCount;
      const warnings: string[] = [];
      for (const warning of aggregate.warnings ?? []) {
        if (typeof warning === 'string' && !warnings.includes(warning)) warnings.push(warning);
      }
      const skippedIds: string[] = [];
      for (const id of aggregate.skippedIds ?? []) {
        if (!skippedIds.includes(id)) skippedIds.push(id);
      }
      const staleRefs: { nodeId: string; preview: string }[] = [];
      for (const ref of aggregate.possiblyStaleBodyRefs ?? []) {
        const refRec = ref as unknown as Record<string, unknown>;
        if (
          typeof ref === 'object' &&
          ref !== null &&
          typeof refRec['nodeId'] === 'string' &&
          typeof refRec['preview'] === 'string' &&
          !staleRefs.some((entry) => entry.nodeId === (refRec['nodeId'] as string))
        ) {
          staleRefs.push({ nodeId: refRec['nodeId'] as string, preview: refRec['preview'] as string });
        }
      }
      const engineNormalized: string[] = [];
      for (const entry of readEngineNormalized(aggregate)) {
        if (!engineNormalized.includes(entry)) engineNormalized.push(entry);
      }
      const revisionsPending =
        typeof aggregate.revisionsPending === 'number'
          ? aggregate.revisionsPending
          : countPendingRevisionsInParser(handle.parser);
      const aggregateRemedy =
        typeof aggregate.revisionsRemedy === 'string' && aggregate.revisionsRemedy
          ? aggregate.revisionsRemedy
          : revisionsRemedy(revisionsPending);
      const revisionsRemedyText = aggregateRemedy ? aggregateRemedy : undefined;

      const revision = store.bumpRevision(handle);
      // One build serves both: the size of the session and the verdict on the composed package. It runs before the
      // new ids are read; a failure is raised where the verdict is used, after the edit is fully recorded.
      let buildFailure: unknown;
      const checked = await handle.parser.buildChecked({ officeVersion: serverOfficeVersion() }).catch((err: unknown) => {
        buildFailure = err ?? new Error('the composed package could not be built');
        // The call fails, but the edit stays in the session, so its size is still measured.
        store.refreshByteSize(handle);
        return undefined;
      });
      if (checked?.bytes) handle.byteSize = checked.bytes.length;
      // A fresh edit invalidates the redo chain (same rule as execute_batch).
      // The drop is signaled on the envelope so no caller discovers the
      // cleared stack via a surprise empty redo.
      const redoClearedDepth = handle.redoStack.length;
      handle.redoStack.length = 0;
      const afterOrder = liveNodeIdsInOrder(handle.ast);
      const createdNodeIds = afterOrder.filter((id) => !beforeIds.has(id));
      const results = attributeCreatedIds(opActions, aggregate.createdByOperation, createdNodeIds);
      // A compose addresses its own new blocks by working names (md_0001): history names only nodes that the document had or has.
      const realTargets = opTargets.filter((id) => beforeIds.has(id) || afterOrder.includes(id));
      store.accumulatePendingAudit(handle, appliedCount, [...realTargets, ...createdNodeIds]);
      const pendingRemedy = revisionsRemedyText ?? revisionsRemedy(revisionsPending);

      // Validation proof: read-only OOXML verdict over the composed package
      // (save_document re-gates before writing; this proof never writes).
      if (!checked) throw buildFailure;
      const validation = checked.validation;
      const rawErrors = Array.isArray(validation.errors) ? validation.errors.slice(0, COMPOSE_VALIDATION_ERRORS_MAX) : [];
      const validationErrors = rawErrors.map((e) => {
        const err = e as { description?: unknown; message?: unknown; xPath?: unknown; path?: unknown };
        const description = String(
          (typeof err.description === 'string' && err.description) ||
            (typeof err.message === 'string' && err.message) ||
            'OOXML validation error'
        ).slice(0, 500);
        const xp =
          typeof err.xPath === 'string' ? err.xPath : typeof err.path === 'string' ? err.path : undefined;
        return xp ? { description, xPath: xp } : { description };
      });

      return {
        ok: true as const,
        sessionId: handle.sessionId,
        opCount: opActions.length,
        appliedCount,
        revision,
        dirty: store.isDirty(handle),
        createdNodeIds,
        ...(aggregate.sampleBody ? { sampleBody: aggregate.sampleBody } : {}),
        ...(aggregate.titleSetFrom ? { titleSetFrom: aggregate.titleSetFrom } : {}),
        ...(aggregate.placeholdersRemaining ? { placeholdersRemaining: aggregate.placeholdersRemaining } : {}),
        results,
        validation: {
          valid: validation.ok,
          errorCount: Array.isArray(validation.errors) ? validation.errors.length : 0,
          errors: validationErrors,
        },
        skippedIds,
        warnings,
        revisionsPending,
        ...(pendingRemedy ? { revisionsRemedy: pendingRemedy } : {}),
        possiblyStaleBodyRefs: staleRefs,
        normalized: mergeNormalized(engineNormalized, readParserNormalizations(handle.parser)),
        ...(attachedWarnings !== undefined && attachedSummary !== undefined
          ? {
              styleGuide: attachedSummary,
              styleGuideWarnings: attachedWarnings,
              styleGuideDefaultsUsed: attachedDefaults,
            }
          : {}),
        ...(redoClearedDepth > 0
          ? {
              redoCleared: true as const,
              redoClearedWarning:
                `This compose cleared ${redoClearedDepth} redo entr${redoClearedDepth === 1 ? 'y' : 'ies'}: ` +
                'a fresh edit invalidates redo, so redo_document now reports an empty stack. ' +
                'Call revert_document to record a fresh redoable state.',
            }
          : {}),
      };
    });
  } catch (err: unknown) {
    return composeErrorFrom(
      err,
      'Retry compose_document with the full Markdown source in one call (open_document first when the session expired).'
    );
  }
}
