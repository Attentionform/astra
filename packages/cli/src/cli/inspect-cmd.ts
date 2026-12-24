import { DocxParser, ToonGenerator } from '@attentionform/astra-engine/internal';
import { VISUAL_PROMPT_LAW, listHeaderFooterParagraphs, packageNotes, placeholderReport, readDocument, splitAtRemedy } from '@attentionform/astra-engine/internal';
import { CLI_NAME, EXIT_OK, type Fidelity, type GlobalOpts, print, printJson, printStderr, resolveInspectWidth } from './output';
import { cleanCliMessage, failHuman, rewriteMcpRemedies } from './errors';
import { hasHelpFlag, printCommandHelp, usage } from './usage';
import { computeDocStats, describePageEstimate, macroFlagsUsageError, macroOptsFromFlags, parseMaxRatioFlag, parseMaxUncompressedBytesFlag, readDocx, withZipCeilingEnv, type ZipCeilingOverrides } from './io';
import { printCliVisualTelemetry, renderCliVisualPage } from './visual-cmd';
import { printRenderNotes, printTocLine, readRenderFlag, rendererLabel, type RenderFlags } from './render-flags';

/** The flags that take a number or an id and select a window or a review record. */
const READ_FLAGS = new Set(['--offset', '--limit', '--around', '--window', '--max-tokens', '--review-offset', '--review-limit', '--revision', '--comment']);

function readInteger(out: GlobalOpts, flag: string, raw: string | undefined, min: number, max: number): number | undefined | 'error' {
  if (raw === undefined) return undefined;
  const n = Number(raw);
  if (!Number.isInteger(n) || n < min || n > max) {
    usage(out, `inspect ${flag} must be an integer ${min}..${max}`);
    return 'error';
  }
  return n;
}

export function parseFidelity(raw: string | undefined): Fidelity | undefined {
  if (raw === undefined) return undefined;
  if (raw === 'outline' || raw === 'compact' || raw === 'standard' || raw === 'full') return raw;
  return undefined;
}

export async function cmdInspect(out: GlobalOpts, args: string[]): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'inspect');
  let file: string | undefined;
  let fidelityRaw: string | undefined;
  let outlineFlag = false;
  let sectionId: string | undefined;
  let maxTextRaw: string | undefined;
  let widthRaw: string | undefined;
  let wrap = false;
  let withVisual = false;
  let pageRaw: string | undefined;
  let formatRaw: string | undefined;
  let maxRatioRaw: string | undefined;
  let maxBytesRaw: string | undefined;
  let allowMacros = false;
  let stripMacros = false;
  let noLegend = false;
  const readRaw: Record<string, string | undefined> = {};
  const includeKinds: Array<'comments' | 'revisions' | 'placeholders'> = [];
  const renderFlags: RenderFlags = {};
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    const rf = readRenderFlag('inspect', args, i, renderFlags, { pdfToImage: true });
    if (rf.matched) {
      if ('error' in rf) return usage(out, rf.error);
      i = rf.next;
      continue;
    }
    if (a === '--fidelity') fidelityRaw = args[++i];
    else if (a === '--outline') outlineFlag = true;
    else if (a === '--section') {
      const value = args[++i];
      if (value === undefined || value.length === 0) return usage(out, 'inspect --section requires a value (a section id or a node id)');
      sectionId = value;
    }
    else if (a === '--max-text') maxTextRaw = args[++i];
    else if (a === '--width') widthRaw = args[++i];
    else if (a.startsWith('--width=')) widthRaw = a.slice('--width='.length);
    else if (a === '--wrap') wrap = true;
    else if (a === '--visual') withVisual = true;
    else if (a === '--page') {
      const value = args[++i];
      if (value === undefined) return usage(out, 'inspect --page requires a value (integer >= 1)');
      pageRaw = value;
    } else if (a.startsWith('--page=')) pageRaw = a.slice('--page='.length);
    else if (a === '--format') {
      const value = args[++i];
      if (value === undefined) return usage(out, 'inspect --format requires a value (png|jpeg)');
      formatRaw = value;
    } else if (a === '--max-ratio') {
      const value = args[++i];
      if (value === undefined) return usage(out, 'inspect --max-ratio requires a value (positive number, e.g. --max-ratio 200)');
      maxRatioRaw = value;
    } else if (a.startsWith('--max-ratio=')) maxRatioRaw = a.slice('--max-ratio='.length);
    else if (a === '--max-uncompressed-bytes') maxBytesRaw = args[++i];
    else if (a.startsWith('--max-uncompressed-bytes=')) maxBytesRaw = a.slice('--max-uncompressed-bytes='.length);
    else if (a === '--allow-macros') allowMacros = true;
    else if (a === '--strip-macros') stripMacros = true;
    else if (a === '--no-legend') noLegend = true;
    else if (READ_FLAGS.has(a)) {
      const value = args[++i];
      if (value === undefined || value.length === 0) return usage(out, `inspect ${a} requires a value`);
      readRaw[a] = value;
    } else if (a === '--include') {
      const value = args[++i];
      if (value === undefined) return usage(out, 'inspect --include requires comments, revisions or placeholders (or several, with commas)');
      for (const kind of value.split(',')) {
        if (kind !== 'comments' && kind !== 'revisions' && kind !== 'placeholders') return usage(out, `inspect --include: unknown kind "${kind}" (use comments, revisions or placeholders)`);
        if (!includeKinds.includes(kind)) includeKinds.push(kind);
      }
    } else if (a.startsWith('--')) return usage(out, `inspect: unknown flag "${a}"`);
    else if (!file) file = a;
    else return usage(out, 'inspect takes exactly one <docx> argument');
  }
  if (!file) return usage(out, 'inspect requires <docx>');
  if (!withVisual) {
    const renderOnly = [
      renderFlags.renderer !== undefined ? '--renderer' : '',
      renderFlags.pdfToImage !== undefined ? '--pdf-to-image' : '',
      renderFlags.allowNetworkReferences !== undefined ? '--allow-network-references/--no-allow-network-references' : '',
      renderFlags.showMarkup !== undefined ? '--show-markup/--no-show-markup' : '',
    ].filter(Boolean);
    if (renderOnly.length > 0) {
      return usage(out, `inspect ${renderOnly.join(', ')} only applies to a rendered page. Add --visual to render one, or drop the flag for the text outline.`);
    }
  }
  if (allowMacros && stripMacros) return usage(out, macroFlagsUsageError());
  const ceilings: ZipCeilingOverrides = {};
  try {
    if (maxRatioRaw !== undefined) ceilings.maxRatio = parseMaxRatioFlag(maxRatioRaw);
    if (maxBytesRaw !== undefined) ceilings.maxUncompressedBytes = parseMaxUncompressedBytesFlag(maxBytesRaw);
  } catch (err: unknown) {
    return usage(out, err instanceof Error ? err.message : String(err));
  }
  if (outlineFlag && fidelityRaw !== undefined && fidelityRaw !== 'outline') {
    return usage(out, 'inspect --outline means --fidelity outline; do not combine it with another --fidelity value');
  }
  const fidelity = outlineFlag ? 'outline' : parseFidelity(fidelityRaw);
  if (fidelityRaw !== undefined && fidelity === undefined) {
    return usage(out, 'inspect --fidelity must be outline|compact|standard|full');
  }
  if (formatRaw !== undefined && formatRaw !== 'png' && formatRaw !== 'jpeg') {
    return usage(out, 'inspect --format must be png|jpeg');
  }
  const visualFormat = formatRaw === 'jpeg' ? 'jpeg' : 'png';
  let visualPage = 1;
  if (pageRaw !== undefined) {
    const n = Number(pageRaw);
    if (!Number.isInteger(n) || n < 1) {
      return usage(out, 'inspect --page must be an integer >= 1');
    }
    visualPage = n;
  }
  let maxTextLength: number | undefined;
  if (maxTextRaw !== undefined) {
    const n = Number(maxTextRaw);
    if (!Number.isInteger(n) || n < 1 || n > 10000) {
      return usage(out, 'inspect --max-text must be an integer 1..10000');
    }
    maxTextLength = n;
  }
  let widthExplicit: number | undefined;
  if (widthRaw !== undefined) {
    const n = Number(widthRaw);
    if (!Number.isInteger(n) || n < 1 || n > 10000) {
      return usage(out, 'inspect --width must be an integer 1..10000');
    }
    widthExplicit = n;
  }
  const width = resolveInspectWidth({ width: widthExplicit, wrap });
  const numbers: Record<string, number | undefined> = {};
  for (const [flag, min, max] of [['--offset', 0, 1_000_000], ['--limit', 1, 200], ['--window', 1, 20], ['--max-tokens', 200, 8000], ['--review-offset', 0, 1_000_000], ['--review-limit', 1, 200], ['--revision', 0, 2_147_483_647], ['--comment', 0, 2_147_483_647]] as const) {
    const n = readInteger(out, flag, readRaw[flag], min, max);
    if (n === 'error') return 2;
    numbers[flag] = n;
  }
  const aroundNode = readRaw['--around'];
  if (aroundNode !== undefined && (numbers['--offset'] !== undefined || numbers['--limit'] !== undefined)) {
    return usage(out, 'inspect --around and --offset/--limit are mutually exclusive: zoom around a node with --around <id> --window <n>, or page with --offset and --limit.');
  }
  if (numbers['--revision'] !== undefined && !includeKinds.includes('revisions')) return usage(out, 'inspect --revision needs --include revisions');
  if (numbers['--comment'] !== undefined && !includeKinds.includes('comments')) return usage(out, 'inspect --comment needs --include comments');
  const windowingRequested = ['--offset', '--limit', '--around', '--window', '--max-tokens'].some((f) => readRaw[f] !== undefined);
  if (windowingRequested && (wrap || widthExplicit !== undefined)) {
    return usage(out, 'inspect --wrap and --width do not apply to a window (--offset, --limit, --around, --window, --max-tokens); drop one of them.');
  }
  let buf: Buffer;
  try {
    buf = await readDocx(file);
  } catch (err: unknown) {
    return failHuman(out, err, { file, fallbackCode: 'E_IO' });
  }
  try {
    // R-8: flag ceilings scope the DocxParser zip-bomb gate for this load.
    const macroOpts = macroOptsFromFlags({ allowMacros, stripMacros });
    const { parser, ast } = await withZipCeilingEnv(ceilings, async () => {
      const p = new DocxParser(buf, macroOpts);
      return { parser: p, ast: await p.getAST() };
    });
    const toon = new ToonGenerator();
    const table = toon.toon(ast, { fidelity, sectionId, maxTextLength, tableNumbers: true });
    // Wrap is human presentation only: human stdout uses the wrapped form,
    // the machine `toon` field below always uses the canonical unwrapped
    // single-line-per-node form. Wrap breaks only at whitespace runs and
    // rejoins with single spaces, so text with multi-space/tab runs does not
    // unwrap byte-identically (single-space text round-trips exactly via
    // unwrapToonText).
    let canonicalText = toon.renderToonText(table);
    // A window, or the comments and tracked changes, are read through the same function as MCP inspect_document.
    const reading =
      windowingRequested || includeKinds.length > 0
        ? readDocument(parser, ast, {
            fidelity,
            sectionId,
            maxTextLength,
            offset: numbers['--offset'],
            limit: numbers['--limit'],
            aroundNode,
            tableNumbers: true,
            window: numbers['--window'],
            maxTokens: numbers['--max-tokens'],
            windowingRequested,
            include: includeKinds,
            reviewOffset: numbers['--review-offset'],
            reviewLimit: numbers['--review-limit'],
            revisionId: numbers['--revision'],
            commentId: numbers['--comment'],
            label: 'inspect',
            cli: true,
            toon,
          })
        : undefined;
    if (windowingRequested && reading) canonicalText = reading.toonText;
    const text = width === undefined || (windowingRequested && reading) ? canonicalText : toon.renderToonText(table, { width });
    const summary = parser.getStructuralSummary();
    const stats = computeDocStats(ast);
    // Pipe contract: stdout stays pure TOON / pure JSON. The engine's
    // `> fidelity: lossy tier: <tier>` first line is a human banner, not a
    // row — strip it from stdout/JSON and re-emit on stderr (human mode
    // only). --json keeps the machine signal as the `fidelity` field below.
    // Whoever asked for `full` got the most there is, so is told nothing.
    const bannerMatch = /^> fidelity:.*(?:\r?\n|$)/.exec(text);
    const fidelityBanner = bannerMatch ? bannerMatch[0].trimEnd() : `> fidelity: lossy tier: ${table.tier}`;
    const pureToon = bannerMatch ? text.slice(bannerMatch[0].length) : text;
    const canonicalBannerMatch = /^> fidelity:.*(?:\r?\n|$)/.exec(canonicalText);
    const pureCanonical = canonicalBannerMatch ? canonicalText.slice(canonicalBannerMatch[0].length) : canonicalText;
    if (!out.json && table.tier !== 'full') printStderr(fidelityBanner);
    print(out, pureToon.trimEnd());
    // The ids that --section accepts, so a caller never has to guess them (a long list is cut).
    const SECTION_IDS_SHOWN = 100;
    const sectionIds = ast.sections.map((s) => s.id);
    const sectionIdsShown =
      sectionIds.slice(0, SECTION_IDS_SHOWN).join(', ') +
      (sectionIds.length > SECTION_IDS_SHOWN ? `, +${sectionIds.length - SECTION_IDS_SHOWN} more` : '');
    print(out, `rows=${table.rows.length} sections=${ast.sections.length} [${sectionIdsShown}] nodes=${summary.nodes.length}`);
    // Outline tier: rows are headings, so say what they are a share of (counted from the live document).
    const outlineCounts = table.tier === 'outline' ? { headings: table.rows.length, nodes: summary.nodes.length, tables: stats.tables + stats.callouts, images: stats.images } : undefined;
    if (outlineCounts) {
      print(out, `outline: rows are headings (${outlineCounts.headings} listed of ${outlineCounts.nodes} nodes; tables=${outlineCounts.tables} images=${outlineCounts.images}); sections are the file's page sections`);
    }
    // A signed package, or one whose namespace prefixes were rewritten at open, says so (stderr in human mode; the JSON envelope carries the same notes).
    const pkgNotes = packageNotes(parser.getPackageReport());
    if (pkgNotes && !out.json) for (const w of pkgNotes.warnings) printStderr(`${CLI_NAME}: WARNING: ${w}`);
    print(out, `words=${stats.words} paragraphs=${stats.paragraphs} pages~${stats.pages} (rough estimate${describePageEstimate(stats) ? `, ${describePageEstimate(stats)}` : ''})`);
    // The paragraphs of the headers and footers, which the rows above do not list, with the ids that edit them.
    const headersAndFooters = listHeaderFooterParagraphs(ast, parser);
    for (const entry of headersAndFooters) {
      const where = `${entry.part} ${entry.pageType}, section${entry.sections.length > 1 ? 's' : ''} ${entry.sections.join(', ')}`;
      for (const p of entry.paragraphs) print(out, `${where}: ${p.id}${p.style ? ` [${p.style}]` : ''} ${JSON.stringify(p.text)}`);
    }
    // What is left to fill, by the names `fill` takes.
    const placeholders = placeholderReport(parser, ast, includeKinds.includes('placeholders'));
    if (placeholders) {
      const names = placeholders.names.slice(0, 20).map((n) => (n.places > 1 ? `${n.name} (${n.places})` : n.name)).join(', ');
      print(out, `placeholders: ${placeholders.count} left: ${names}${placeholders.names.length > 20 ? `, +${placeholders.names.length - 20} more` : ''}`);
      for (const place of placeholders.places ?? []) print(out, `placeholder ${place.name} at ${place.target ?? place.part}: ${place.text ?? (place.sample ? 'sample picture' : 'picture')}`);
    }
    // Would-be normalizations: the allowlist healing a save would apply
    // (dry-run preview over a DOM clone, nothing written). Clean documents
    // print nothing here; the --json envelope always carries the array.
    let pendingNormalizations: string[] = [];
    try {
      pendingNormalizations = parser.getPendingNormalizations();
    } catch {
      pendingNormalizations = [];
    }
    for (const n of pendingNormalizations.slice(0, 10)) {
      print(out, `would-be normalize: ${String(n).slice(0, 500)}`);
    }
    if (pendingNormalizations.length > 10) {
      print(out, `would-be normalize: +${pendingNormalizations.length - 10} more (total ${pendingNormalizations.length}; save applies them)`);
    }
    if (reading && windowingRequested) {
      print(out, `window: offset=${String(reading.offset)} returned=${String(reading.returnedNodes)} of ${String(reading.totalNodes)} hasMore=${String(reading.hasMore)} nextOffset=${String(reading.nextOffset)}${reading.truncated ? ' truncated=true' : ''}`);
      if (typeof reading.note === 'string') print(out, `note: ${reading.note}`);
      if (typeof reading.remedy === 'string') print(out, `next: ${cliNextHint(reading)}`);
    }
    if (reading?.comments) printReviewRecords(out, 'comments', reading.comments);
    if (reading?.revisions) printReviewRecords(out, 'revisions', reading.revisions);
    if (!noLegend) print(out, `Flags: [B]=bold [I]=italic [C:hex]=color [SZ:n]=half-points [RS:n]=run style [J:v]=just [N:id/level]=numbering (level from 1) [TBL]=table [IMG]=image [EQ]=equation [CITE]=citation [CMT]=comment [TRK]=tracked [DEL]/[INS]=paragraph deleted/inserted by a tracked change [del]/[ins] in a table=row or cell deleted/inserted [LNK]=link [BKMK]=bookmark [+ADDED]/[~MODIFIED]=diff [HDR]/[ZEBRA]=table look [CH:t]/[CH:?]=chart type/? [RID:id]=chart rel-id (spanN)/hidden-cover grid; placeholders [Image]/[Equation]/[Field]/[Page Break]/[Table RxC]/[Chart]/[3D Chart].`);
    if (!noLegend) print(out, 'Escapes: Text and Header write tabs and breaks as JSON string escapes (\\t tab, \\n line break, \\f page break, \\u000b column break, \\\\ backslash); keep them in the text of an operation, or the edit removes them.');
    if (!noLegend) print(out, `  Units: [SZ:28]=14pt (SZ is w:sz half-points); fontSize/sz bare numbers are half-points (24->w:sz 24); points only via "Npt" strings ("12pt"->w:sz 24).`);
    // Sprint 6 Track B: --visual adds spatial telemetry (<500 tok) always,
    // plus headless PNG renders (JPEG opt-in) as file paths. Missing
    // LO/pdftoppm degrades gracefully (telemetry still prints, images skip
    // with an E_DEPENDENCY hint on stderr) — exit stays 0.
    let visual: unknown = undefined;
    if (withVisual) {
      try {
        // Alias-real render: same shared path as `visual --out` (same
        // `pages: [page]` + `format` args), so the same --page/--format pair
        // yields byte-identical images. Telemetry names the EFFECTIVE
        // (clamped) page and the renderer's own page count, matching
        // `visual` exactly.
        const rendered = await renderCliVisualPage(buf, visualPage, visualFormat, renderFlags);
        const picked = rendered.images.find((img) => img.page === visualPage) ?? rendered.images[0];
        const telemetry = printCliVisualTelemetry(out, ast, summary, picked?.page ?? visualPage, rendered.totalPages, rendererLabel(rendered.renderer));
        printRenderNotes(rendered);
        printTocLine(out, rendered.toc);
        for (const img of rendered.images) {
          print(out, `visual: page-${img.page} ${img.path} (${img.bytes}B ${img.format})`);
        }
        visual = {
          telemetry,
          promptLaw: VISUAL_PROMPT_LAW,
          images: rendered.images,
          // Guard: never emit `totalPages: 0` — the renderer contract is >=1
          // page (it throws otherwise); fall back to the telemetry total if
          // violated.
          totalPages: rendered.totalPages >= 1 ? Math.floor(rendered.totalPages) : telemetry.totalPages,
          outDir: rendered.outDir,
          ...(rendered.renderer ? { renderer: rendered.renderer } : {}),
          ...(rendered.rasterizer ? { rasterizer: rendered.rasterizer } : {}),
          ...(rendered.references ? { references: rendered.references } : {}),
          ...(rendered.markup ? { markup: rendered.markup } : {}),
          ...(rendered.toc ? { toc: rendered.toc } : {}),
        };
      } catch (err: unknown) {
        const code = (err as { code?: unknown })?.code;
        const msg = err instanceof Error ? err.message : String(err);
        // A missing renderer (E_DEPENDENCY) and a package whose references cannot be checked (E_SECURITY) leave the
        // text inspection intact: telemetry prints, the render is skipped, and the stderr line says what to do.
        if (code === 'E_DEPENDENCY' || code === 'E_SECURITY') {
          const clean = cleanCliMessage(rewriteMcpRemedies(msg));
          // Degrade path still describes the requested page (nothing was
          // rendered, so there is no clamped pick and no renderer page
          // count to name: the marker stays word-layout-based, which is
          // honest here because no image contradicts it).
          const telemetry = printCliVisualTelemetry(out, ast, summary, visualPage);
          const propRemedy = (err as { remedy?: unknown }).remedy;
          const msgRemedy = splitAtRemedy(clean).remedy;
          const remedy =
            typeof propRemedy === 'string' && propRemedy.trim() !== ''
              ? cleanCliMessage(rewriteMcpRemedies(propRemedy))
              : msgRemedy && msgRemedy.trim() !== ''
                ? msgRemedy
                : 'install LibreOffice (soffice in PATH) and retry';
          const bare = clean.replace(/^\[?E_[A-Z_]+\]?:?\s*/, '').replace(/\s*Remedy:.*$/, '');
          if (!out.json || out.verbose) printStderr(`${CLI_NAME}: error: [${String(code)}] ${bare}. Remedy: ${remedy.replace(/\.$/, '')}; telemetry above still applies`);
          visual = { telemetry, promptLaw: VISUAL_PROMPT_LAW, images: [], skipped: String(code), error: bare, remedy };
        } else {
          return failHuman(out, err, { file, fallbackCode: 'E_VALIDATION' });
        }
      }
    }
    printJson(out, {
      ok: true,
      file,
      fidelity: table.tier,
      rowCount: table.rows.length,
      sections: ast.sections.length,
      sectionIds: ast.sections.map((s) => s.id),
      nodes: summary.nodes.length,
      words: stats.words,
      paragraphs: stats.paragraphs,
      pages: stats.pages,
      ...(outlineCounts ? { outline: outlineCounts } : {}),
      toon: pureCanonical,
      ...(headersAndFooters.length > 0 ? { headersAndFooters } : {}),
      ...(placeholders ? { placeholders } : {}),
      ...(reading && windowingRequested
        ? { window: { offset: reading.offset, limit: reading.limit, returnedNodes: reading.returnedNodes, totalNodes: reading.totalNodes, hasMore: reading.hasMore, nextOffset: reading.nextOffset, truncated: reading.truncated, ...(reading.remedy !== undefined ? { remedy: cliNextHint(reading) } : {}), ...(reading.aroundResolvedTo !== undefined ? { aroundResolvedTo: reading.aroundResolvedTo } : {}), ...(reading.note !== undefined ? { note: reading.note } : {}) } }
        : {}),
      ...(reading?.comments !== undefined ? { comments: reading.comments } : {}),
      ...(reading?.revisions !== undefined ? { revisions: reading.revisions } : {}),
      pendingNormalizations,
      ...(pkgNotes ? { packageNotes: pkgNotes } : {}),
      ...(withVisual && visual !== undefined ? { visual } : {}),
    });
    return EXIT_OK;
  } catch (err: unknown) {
    return failHuman(out, err, { file, fallbackCode: 'E_VALIDATION' });
  }
}


/** Prints the comments or tracked changes that `--include` asked for: one line each, and the paging hint when there are more. */
function printReviewRecords(out: GlobalOpts, kind: 'comments' | 'revisions', records: unknown): void {
  const rec = records as { comments?: Array<{ id: number; author?: string; text?: string; textLength?: number }>; total?: number; nextOffset?: number; thread?: Array<{ id: number; author?: string; text?: string }>; revisions?: Array<Record<string, unknown>>; group?: Array<Record<string, unknown>> } | undefined;
  if (!rec) return;
  if (kind === 'comments') {
    const list = rec.thread ?? rec.comments ?? [];
    print(out, `comments: ${rec.thread ? `thread of ${list.length}` : `${list.length} of ${String(rec.total ?? list.length)}`}${rec.nextOffset !== undefined ? ` (next --review-offset ${rec.nextOffset})` : ''}`);
    for (const c of list) print(out, `  #${c.id} ${c.author ?? ''}: ${String(c.text ?? '').replace(/\s+/g, ' ')}`);
    return;
  }
  // One line per change, as Word lists them; a change that spans paragraphs (a row, cells, several paragraphs) lists
  // them below it, so that one of them can be resolved alone with `target`.
  const list = rec.revisions ?? rec.group ?? [];
  print(out, `revisions: ${list.length}${rec.total !== undefined ? ` of ${String(rec.total)}` : ''}${rec.nextOffset !== undefined ? ` (next --review-offset ${rec.nextOffset})` : ''}`);
  for (const r of list) {
    const ids = Array.isArray(r.ids) ? (r.ids as number[]) : [];
    const scope = typeof r.scope === 'string' ? ` ${r.scope}` : '';
    const more = ids.length > 1 ? ` (${ids.length} ids, any of them selects the change)` : '';
    print(out, `  #${String(r.id)} ${String(r.kind ?? '')}${scope} ${String(r.author ?? '')}: ${String(r.fullText ?? r.text ?? '').replace(/\s+/g, ' ').slice(0, 200)}${more}`);
    const pieces = Array.isArray(r.pieces) ? (r.pieces as Array<{ nodeId?: string; text?: string }>) : [];
    for (const piece of pieces) print(out, `      ${piece.nodeId ?? '-'}: ${String(piece.text ?? '').replace(/\s+/g, ' ')}`);
    if (typeof r.piecesTotal === 'number') print(out, `      ... ${r.piecesTotal - pieces.length} more paragraphs`);
  }
  if (list.some(r => Array.isArray(r.pieces))) print(out, '  (resolve one paragraph of a change alone: trackedChange accept|reject with target <nodeId>)');
}

/** What to do after a window that did not show everything, in command-line words. */
function cliNextHint(reading: { hasMore?: unknown; nextOffset?: unknown; limit?: unknown; truncated?: unknown; totalNodes?: unknown; returnedNodes?: unknown }): string {
  const more = reading.hasMore === true ? `read the next rows with --offset ${String(reading.nextOffset)} --limit ${String(reading.limit)}; ` : '';
  const cut = reading.truncated === true ? 'the window was cut to fit --max-tokens; ' : '';
  return `${cut}${more}zoom to one place with --around <id> --window 5 (find an id with ${CLI_NAME} search <docx> <text>).`;
}
