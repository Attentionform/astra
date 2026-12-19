/**
 * Markdown composer: compiles a Markdown string to validated engine ops.
 *
 * Pure compiler except for asset reads: `compileMarkdown` maps Markdown blocks
 * to canonical operation JSON; `composeDocument` feeds that list through the
 * existing `executeBatch` path unchanged, so every gate (schema, quotas,
 * structural checks, atomic rollback) applies as usual. When image or chart
 * path references are present, `compileMarkdown` reads those files from disk
 * under an explicit allowed directory (otherwise it fails closed); all other
 * validation still throws before any caller can write.
 *
 * Supported input (anything else fails closed with a line number):
 * - `#` / `##` / `###` headings: paragraph insert + named-style apply
 *   (`Heading1`..`Heading3`). Deeper levels fail. Inline bold, italic, code,
 *   and links inside headings get run splitting (see inline notes below).
 * - Paragraphs separated by blank lines. Single newlines inside one
 *   paragraph join with a space (documented). Inline bold, italic, code, and
 *   links get run splitting.
 * - Flat bullet (`-`, `*`, `+`) and ordered (`1.`, `1)`) lists: one
 *   paragraph insert per item plus a single `list` create op carrying real
 *   `numPr` numbering. Ordered start numbers are ignored (documented).
 *   Nested lists, task items, and block content inside items fail. Inline
 *   spans inside items get run splitting.
 * - GitHub-style tables with a header separator row: `insert` table op
 *   (grid column counts, repeat header row) plus one `setCellShading` op per
 *   header cell (light gray fill, or the guide `tables.headerFill` when a
 *   style guide is active — Markdown carries no per-table styling, so the
 *   guide wins outright). Rows whose cell count differs from the header
 *   fail. Column alignment markers are accepted and ignored
 *   (documented). Footnote markers and images inside cells fail (cell text
 *   has no anchorable node of its own). Bold, italic, code, and link markup
 *   inside cells fail as well (cells carry plain strings only); move rich
 *   text into a body paragraph. Citation keys inside cells are allowed: they
 *   are plain text replacements (`[@key]` becomes `[n]`) that feed the
 *   bibliography without needing an anchor.
 * - `---` / `***` / `___` rules: real divider inserts. No page-break or
 *   section-break op is ever emitted, so break spam is impossible here.
 * - Fenced (or indented) code: paragraph insert with line breaks preserved
 *   (they land as `w:br`), the template Code character style on the runs
 *   (the guide's code font, body text colour, 10pt) with block shading, border, and indent on the
 *   paragraph, and the fence language in a bookmark so exporters rebuild
 *   the fence with its tag. Fence content stays fully literal: no footnote, endnote,
 *   citation, image, chart, or markup processing happens inside it. Fences
 *   tagged `chart`/`mermaid` fail (use a chart path reference instead, see
 *   below).
 * - Footnote references `[^label]` in paragraphs, headings, and list items,
 *   with `[^label]: body` definitions collected independently
 *   of position (use-before-define is fine). Markers are stripped from the
 *   inserted text; each note becomes a real `footnote` insert anchored to
 *   its paragraph node. Undefined references, unused definitions, and empty
 *   bodies fail. Notes inside notes fail. Markers may sit inside bold or
 *   italic runs; markers inside inline code stay literal.
 * - Endnote references `[^en-name]` with `[^en-name]: body` definitions use
 *   the same shape as footnotes but route through the existing `endnote`
 *   insert path. Any label starting with `en-` is an endnote; all other
 *   labels are footnotes. Rules match footnotes: use-before-define is fine,
 *   markers strip from text, undefined references, unused definitions, and
 *   empty bodies fail, notes inside notes fail.
 * - Citation keys `[@key]` with `[@key]: entry` definitions. Keys hold
 *   letters, digits, and `:`, `_`, `-` (must start with a letter or digit).
 *   Each in-text key becomes `[n]` where `n` follows first appearance order,
 *   and the compiler appends a `References` heading plus one paragraph per
 *   entry (`[n] entry`) in that order. Entries are manual text: no formatter
 *   runs here, the definition body is used verbatim (documented manual
 *   pattern, no formatter engine). Undefined keys, unused definitions, empty
 *   bodies, and duplicate definitions fail. Definitions must stand alone as
 *   their own block. Keys inside fenced code and inline code stay literal.
 *   Keys inside footnote or endnote bodies fail (move the citation into body
 *   text). Multi-key brackets such as `[@a; @b]` fail: write one bracket per
 *   key.
 * - Image and chart path references as standalone block images:
 *   `![alt](path)` on its own paragraph. When the target ends with `.json`
 *   (any case) it is a chart definition file; otherwise it is an image file.
 *   Both require an explicit allowed directory (see options): the reference
 *   resolves against it and stays jailed inside it (symlinks canonicalized,
 *   outside paths fail). Images become real `image` inserts with file bytes
 *   embedded as a data URL and alt text preserved; charts become real
 *   `chart` inserts with type, title, categories, and series read from the
 *   JSON file. Inline base64 data-URL images (`![alt](data:image/png;base64,
 *   ...)`) need no allowed directory: the bytes decode in memory, validate
 *   against the same magic-byte and size gates (decoded output capped at
 *   fifteen megabytes, garbage fails closed), and embed through the same
 *   image insert path with fitted sizes. Image inserts carry fitted `width`/`height` (EMUs) decoded
 *   from the file's intrinsic pixel size at 96 DPI, capped to the page
 *   content box (6in wide, 9in tall) with the height scaled in proportion,
 *   so pictures keep their aspect ratio instead of stretching to the engine
 *   fallback box. Files whose pixel size cannot be decoded omit the size and
 *   fall back to the engine defaults; this fallback is the known sizing gap.
 *   Undecodable means any of: truncated headers (PNG under 24 bytes, GIF
 *   under 10, BMP under 26, WEBP under 16, TIFF under 8); BMP with an
 *   unsupported DIB size (neither 12 nor >= 40); JPEG with no start-of-frame
 *   marker (SOS or EOI hit first) or a truncated frame or segment length;
 *   WEBP that is not RIFF/WEBP, carries an unknown chunk (not VP8, VP8L, or
 *   VP8X), or truncates inside the chunk size fields; TIFF with a bad byte
 *   order or magic, a bad IFD offset or entry count (zero or over 200), a
 *   missing width or height tag, or width/height stored in an unsupported
 *   field type or count; SVG with no `svg` tag, no usable width, height, or
 *   viewBox (missing, unparsable units, non-positive numbers), or viewBox
 *   parts that are not four finite numbers; any decoded dimensions that are
 *   non-finite, non-positive, or over 100000 px; or fitted EMUs that are
 *   non-finite or non-positive. Inline images
 *   mixed with text fail (use a standalone block).
 *   Remote URLs as references fail (no network fetch; attach
 *   bytes via the allowed directory, or paste an inline data URL instead).
 *   Missing files, bad extensions, bad magic bytes, bad chart JSON, and paths
 *   outside the allowed directory fail with a line number. Without an allowed
 *   directory, any path reference fails closed (inline data URLs still work,
 *   since they carry their own bytes).
 * - Inline spans in paragraphs, headings, and list items: `**bold**`,
 *   `__bold__`, `*italic*`, `_italic_`, `` `code` ``, and `[text](url)`.
 *   Spans become multiple runs inside one paragraph (run splitting): bold
 *   sets `w:b`, italic sets `w:i`, code sets a monospace face, links become
 *   real `w:hyperlink` entries with external relationships plus the usual
 *   link color and underline. Combined spans (bold italic, bold link) keep
 *   both properties. Autolinks (`<https://...>`, `<user@...>`) still fail as
 *   raw HTML (write `[text](url)` instead). Bad link schemes (`javascript:`,
 *   `data:`, `vbscript:`, `file:`) fail. Images and raw HTML inside text
 *   fail. Unsupported inline markup stays literal text.
 *
 * Fail-closed with `E_VALIDATION` + line number: remote image URLs, raw HTML
 * (block or inline, including autolinks), custom-style syntax (`:::` fences,
 * `{#id}`/`{.class}` heading attributes), tables, headings or images inside a quote, deeper
 * headings, nested tables (only expressible via HTML, caught by that rule),
 * and any other unlisted block shape. Inputs larger than
 * `COMPOSE_MARKDOWN_MAX_BYTES` UTF-8 bytes fail closed with `E_LIMIT`
 * before the lexer runs (split the manuscript and retry). Alert blockquotes (`> [!NOTE]` and the
 * matching TIP, IMPORTANT, WARNING, CAUTION tags) compile to real `callout`
 * containers (an optional bold-only first line becomes the callout title;
 * bold, italic, code and links in the title and body are kept, while images,
 * raw HTML and note markers fail closed so no content is
 * silently dropped). Any other `>` quote compiles to paragraphs in the
 * `Quote` style (see `compileQuote` in compile.ts). Alert tags carry no
 * explicit theme syntax, so a guided compose skins them with the guide
 * `callouts.defaultTheme`; guideless composes keep the legacy per-tag map.
 *
 * Anchoring: the first insert anchors to `end` (last live node) with
 * `after`; every later insert chains onto the previously minted id, and
 * follow-up ops (style, list, shading, footnote, endnote) target minted ids.
 * Ids are deterministic (`md_0001`, ...) so repeated compiles of one source
 * give identical op JSON, except image and chart file bytes which depend on
 * file content (ids stay deterministic, fitted image sizes likewise derive
 * from the same file bytes). `composeDocument` appends, with one narrow
 * exception: an untouched built-in template. Its placeholder body (the region
 * between the `astra_body_start` and `astra_body_end` bookmarks) or, for
 * blank, its lone empty paragraph is replaced after the composed chunks
 * commit. The region is replaced only when its canonical hash matches the hash
 * shipped with the engine (see template-seed.ts); an edited region, a removed
 * marker or an already-composed template appends instead and adds a warning
 * with a TEMPLATE_* reason code. Nothing outside the placeholder body is removed.
 *
 * There is no template option: the template is chosen when the document is created, and compose only adds to the document it is given.
 *
 * Atomicity: input errors throw from `compileMarkdown` before any batch
 * runs (zero writes). Runtime failures roll back through the engine's own
 * per-batch guarantee. Sources compiling past the per-batch op cap are
 * applied as sequential chunks; chunk N+1 is only attempted after chunk N
 * commits, so a mid-commit runtime failure can leave earlier chunks applied
 * (same exposure as any multi-batch caller; deterministic validation
 * failures still write nothing because they throw at compile time). Inline
 * run splitting runs after all chunks commit; it validates at compile time,
 * and any unexpected runtime failure there restores a pre-batch package
 * snapshot (whole zip including relationships, so no half-split paragraph
 * or orphan relationship survives). Span segments normalize newlines to
 * spaces before runs emit, so `w:t` output never carries raw line breaks:
 * single newlines inside a paragraph read as spaces, matching the plain
 * insert text.
 */

import { linkColourOf, linkUnderlineOf } from '../operations/link-colour';
import { findTemplateContents, rebuildContentsOperations } from './template-contents';
import { anchorLoneFormula, appendRunText } from '../ooxml/paragraph-text';
import { XMLSerializer } from '@xmldom/xmldom';
import { DOMParser } from '../ooxml/dom-parser';
import {
  type ExecutionResult,
  ENGINE_MAX_OPS,
  LITERAL_FORMULA_WARNING,
  OperationEngine,
} from '../operation-engine';
import { type Operation, validateOperationsStrict } from '../operation-schema';
import { ensureQuoteStyle, QUOTE_STYLE_ID } from '../ooxml/quote-style';
import { anchorAliasOf } from '../anchor-alias';
import { resolveTableSelector } from '../table-selector';
import type { DocxParser } from '../parser';
import type { DocumentAST } from '../ast';
import { createWordElement } from '../ooxml/ns';
import { readFrontMatter } from './front-matter';
import { frontMatterFill, placeholdersForField } from './front-matter-fill';
import { ensurePlaceholderStyle } from '../ooxml/placeholder-text';
import { latexToOmmlElement } from '../ooxml/omml';
import { equationOf, equationProblem, type EquationOperation } from '../operations/equation';
import { assertSafeLatex, assertValidConvertedParagraph } from '../operations/equation';
import { insertRunAtOffset } from '../operations/footnote';
import { takeRevisionId } from '../ooxml/revision-ids';
import { HYPERLINK_REL_TYPE } from '../operations/hyperlink';
import { allocateSafeHyperlinkRId } from '../manipulators/relationships';
import { auditExternalRelTarget } from '../ooxml/xxe-guard';
import { compileMarkdownDetailed, resolveComposeStyleGuide } from './compile';
import { contentBoxOf, columnLayoutNote } from '../operations/chart-size';
import { lastSection, locateNode } from '../parser/sections';
import { sortChildrenBySchema, PPR_CHILD_ORDER, RPR_CHILD_ORDER } from '../ooxml/schema-order';
import { NumberingManipulator } from '../manipulators/numbering';
import { inlineCodeFont } from './constants';
import { emptyParagraphAfterCover, loneEmptyParagraphIds } from './pristine-seed';
import { joinHeadingList, opensWithChapterHeading, paragraphStyleOf, profileOf } from './template-profile';
import { fillSlot, markTemplateComposed, planTemplateSeed, readTemplateMarker, removeBoundaries, splitLeadingSubtitle, splitLeadingTitle, type TemplateSeedPlan } from './template-seed';
import { applyDocumentIdentity } from '../document-title';
import { listPlaceholders, placeholderMarkOperations } from '../placeholders';
import type { StyleGuideConfig } from '../style-guide/types';
import { nlToSpace, segmentsNeedSplit } from './text-spans';
import type { SpanSegment } from './text-spans';
import { relationshipsRoot, createRelationshipElement } from '../ooxml/relationships-dom';

// Barrel: historical deep import stays working; canonical homes above.
export * from './constants';
export * from './text-spans';
export * from './assets';
export * from './compile';

/**
 * Options for `composeDocument`: where the new content goes, which style guide to use, and the folder that images and charts are read from.
 */
export interface ComposeOptions {
  /**
   * From a Markdown template: the variables that its text used (so that they are not reported as unused) and those that have no value, whose
   * `[name]` is marked as a placeholder.
   */
  templateVariables?: { used: readonly string[]; unfilled: readonly string[] };
  /** The number of operations in each chunk, when you want fewer than the engine's limit. */
  chunkSize?: number;
  /** The folder that image and chart paths are resolved in. A Markdown image or chart reference throws an error, with a remedy, when this is missing. */
  allowedDir?: string;
  /** More folders that an image or chart may be in, looked at after `allowedDir`. The command line gives the folder of the Markdown file and `--allowed-dir`. */
  moreAllowedDirs?: string[];
  /**
   * The style guide in use. Composed tables, charts, callouts and code blocks take their look from it, and an explicit parameter still wins. Markdown has no syntax for a table or alert theme,
   * so the guide's `tables.headerFill` and `callouts.defaultTheme` apply to composed tables and `> [!TAG]` alerts. Without a guide, the built-in default guide applies. `'legacy'` gives the older
   * look, with grey table headers and no header text colour.
   */
  styleGuide?: StyleGuideConfig | 'legacy';
  /** Treat `$...$` as inline math (default off: prices and shell text can look like math). */
  dollarMath?: boolean;
  /**
   * Where the composed blocks go: a live node id, `start` or `end`. Absent = after the last node. The blocks keep
   * their order; the first one is placed against `anchor` and the rest follow it.
   */
  anchor?: string;
  /** Side of `anchor` the first block goes on. Default `after`. */
  position?: 'before' | 'after';
  /** The prefix of the ids that are made for the new nodes. Without it, the next free prefix for this document is used. */
  idPrefix?: string;
  /** Called with the operations that are about to run, which leave out what filled a title slot of a template. */
  onOperations?: (operations: Operation[]) => void;
  /**
   * `"replace"` removes the sample body of a built-in template even when a person edited it. Without it, only an untouched sample body is replaced, and new
   * content is appended after an edited one. It needs a document that still has a sample body, and it cannot be used with `anchor`.
   */
  body?: 'replace';
}

/**
 * The id prefix the next compose of a document uses: `md` (ids `md_0001`...) when no earlier compose left such
 * ids, else the first of `md2`, `md3`... that no live node id uses. Ids of an earlier compose stay valid, and a
 * document can be built in several compose calls.
 */
export function nextComposeIdPrefix(ast: { sections: Array<{ nodes: Array<{ id: string }> }> }): string {
  const live = new Set<string>();
  for (const section of ast.sections ?? []) for (const node of section.nodes ?? []) live.add(node.id);
  const used = (prefix: string): boolean => {
    for (const id of live) if (id.startsWith(`${prefix}_`)) return true;
    return false;
  };
  if (!used('md')) return 'md';
  for (let n = 2; ; n++) if (!used(`md${n}`)) return `md${n}`;
}

/** Names every formula of the input that cannot be converted, when there is more than one, before anything is written. */
function refuseUnconvertibleMath(doc: Document, operations: readonly Operation[]): void {
  const problems: string[] = [];
  const spansIn = (value: unknown): void => {
    if (Array.isArray(value)) { for (const item of value) spansIn(item); return; }
    if (value === null || typeof value !== 'object') return;
    const span = value as { math?: unknown; text?: unknown; line?: number };
    if (span.math && typeof span.text === 'string') {
      const problem = equationProblem(doc, span.text, 'latex');
      if (problem) problems.push(`line ${span.line ?? 1}: ${problem}`);
      return;
    }
    for (const item of Object.values(value)) spansIn(item);
  };
  for (const op of operations) {
    const equation = op.action === 'equation' ? equationOf(op as unknown as EquationOperation) : undefined;
    if (equation) {
      const problem = equationProblem(doc, equation.latex, equation.mode);
      if (problem) problems.push(`equation '${equation.latex.slice(0, 60)}': ${problem}`);
    }
    spansIn((op as { params?: unknown }).params);
  }
  if (problems.length > 1) throw new Error(`E_VALIDATION: ${problems.length} formulas cannot be converted. ${problems.join(' | ')}`);
}

function applyInlineSpans(
  parser: DocxParser,
  ast: { sections: Array<{ nodes: Array<{ id: string; xml?: Element; version: number }> }> } & Record<string, unknown>,
  operations: Operation[],
  codeFont: string
): void {
  const docParser = parser as unknown as {
    getNode(id: string): Element | undefined;
    getDocumentDom(): Document;
    getZipAdapter(): {
      hasFile(p: string): boolean;
      readText(p: string): string;
      writeText(p: string, text: string): void;
    };
  };
  const liveAst = ast as unknown as {
    relationships: Record<string, { type: string; target: string; targetMode: string }>;
    sections: Array<{ nodes: Array<{ id: string; xml?: Element; version: number }> }>;
  };
  type SpanTarget = { id: string; spans: SpanSegment[]; part: 'paragraph' | 'calloutTitle' | 'calloutBody' };
  const targets: SpanTarget[] = [];
  for (const op of operations) {
    const rec = op as unknown as Record<string, unknown>;
    const params = rec['params'] as Record<string, unknown> | undefined;
    const id = String(rec['id'] ?? '');
    if (!id) continue;
    if (rec['action'] === 'callout') {
      const titleSpans = params?.['mdTitleSpans'] as SpanSegment[] | undefined;
      const bodySpans = params?.['mdBodySpans'] as SpanSegment[] | undefined;
      if (Array.isArray(titleSpans) && segmentsNeedSplit(titleSpans)) targets.push({ id, spans: titleSpans, part: 'calloutTitle' });
      if (Array.isArray(bodySpans) && segmentsNeedSplit(bodySpans)) targets.push({ id, spans: bodySpans, part: 'calloutBody' });
      continue;
    }
    if (rec['action'] !== 'insert' || rec['type'] !== 'paragraph') continue;
    const rawSpans = params?.['mdSpans'] as SpanSegment[] | undefined;
    if (!Array.isArray(rawSpans) || !segmentsNeedSplit(rawSpans as SpanSegment[])) continue;
    targets.push({ id, spans: rawSpans as SpanSegment[], part: 'paragraph' });
  }
  for (const target of targets) {
    const { id, spans, part } = target;
    let node: { id: string; xml?: Element; version: number } | undefined;
    for (const section of liveAst.sections) {
      const found = section.nodes.find((n) => n.id === id);
      if (found) {
        node = found;
        break;
      }
    }
    if (!node?.xml) {
      throw new Error(
        `E_VALIDATION: line 1: span target paragraph '${id}' is missing after compose. Remedy: retry the compose without manual edits in between.`
      );
    }
    let para = node.xml as Element;
    // A callout is a one-cell table: its title paragraph comes first (only when a title exists) and the body paragraph is last.
    // The callout's own run formatting (title bold + theme colour, body colour) is read back from the run being replaced.
    let baseRPr: Element | undefined;
    if (part !== 'paragraph') {
      const cellParas = Array.from(para.getElementsByTagName('w:p'));
      const hasTitle = cellParas.length > 1;
      const picked = part === 'calloutTitle' ? (hasTitle ? cellParas[0] : undefined) : cellParas[cellParas.length - 1];
      if (!picked) continue;
      para = picked;
      const firstRun = Array.from(para.childNodes).find((k) => k.nodeType === 1 && (k as Element).tagName === 'w:r') as Element | undefined;
      const rPrEl = firstRun ? Array.from(firstRun.childNodes).find((k) => k.nodeType === 1 && (k as Element).tagName === 'w:rPr') : undefined;
      baseRPr = rPrEl ? (rPrEl as Element) : undefined;
    }
    const doc = para.ownerDocument;
    if (!doc) continue;
    const keptFootRefs: Element[] = [];
    let keptBox: Element | undefined;
    const kids = Array.from(para.childNodes);
    // A bookmark around a note mark (its label) goes where the mark goes.
    const marksAround = new Map<Node, { before: Element[]; after: Element[] }>();
    const bookmarks = (from: Node, step: 'previousSibling' | 'nextSibling', tag: string): Element[] => {
      const found: Element[] = [];
      for (let n = from[step]; n && (n as Element).tagName === tag; n = n[step]) found.push(n as Element);
      return found;
    };
    for (const kid of kids) {
      const el = kid as Element;
      if (el.nodeType === 1 && el.getElementsByTagName('w:footnoteReference').length > 0) {
        marksAround.set(el, { before: bookmarks(el, 'previousSibling', 'w:bookmarkStart').reverse(), after: bookmarks(el, 'nextSibling', 'w:bookmarkEnd') });
      }
    }
    for (const kid of kids) {
      if (kid.nodeType !== 1) {
        if (kid.nodeType === 3 && kid.nodeValue && kid.nodeValue.trim().length === 0) {
          para.removeChild(kid);
        }
        continue;
      }
      const el = kid as Element;
      if (el.tagName === 'w:pPr') continue;
      const refs = el.getElementsByTagName('w:footnoteReference');
      const endRefs = el.getElementsByTagName('w:endnoteReference');
      if ((refs && refs.length > 0) || (endRefs && endRefs.length > 0)) {
        keptFootRefs.push(el);
        continue;
      }
      if (el.tagName === 'w:hyperlink') {
        para.removeChild(el);
        continue;
      }
      if (el.tagName === 'w:r' || el.tagName === 'w:ins' || el.tagName === 'w:del') {
        para.removeChild(el);
        continue;
      }
      // The check box of a task item stays; the text goes after it.
      if (el.tagName === 'w:sdt') {
        keptBox = el;
        continue;
      }
      para.removeChild(el);
    }
    const linkColour = linkColourOf(parser);
    const buildRun = (seg: SpanSegment): Element => {
      const run = createWordElement(doc, 'w:r');
      const needsRPr = seg.bold || seg.italic || seg.strike || seg.underline || seg.vertAlign || seg.code || seg.linkUrl !== undefined || baseRPr !== undefined;
      if (needsRPr) {
        const rPr = createWordElement(doc, 'w:rPr');
        const baseBold = baseRPr !== undefined && baseRPr.getElementsByTagName('w:b').length > 0;
        const baseColor = baseRPr?.getElementsByTagName('w:color')[0]?.getAttribute('w:val') ?? undefined;
        if (seg.bold || baseBold) rPr.appendChild(createWordElement(doc, 'w:b'));
        if (seg.italic) rPr.appendChild(createWordElement(doc, 'w:i'));
        if (seg.strike) rPr.appendChild(createWordElement(doc, 'w:strike'));
        if (seg.code) {
          const rFonts = createWordElement(doc, 'w:rFonts');
          rFonts.setAttribute('w:ascii', codeFont);
          rFonts.setAttribute('w:hAnsi', codeFont);
          rPr.appendChild(rFonts);
        }
        if (seg.linkUrl === undefined && baseColor) {
          const color = createWordElement(doc, 'w:color');
          color.setAttribute('w:val', baseColor);
          rPr.appendChild(color);
        }
        if (seg.linkUrl !== undefined) {
          const color = createWordElement(doc, 'w:color');
          color.setAttribute('w:val', linkColour);
          rPr.appendChild(color);
          const underline = createWordElement(doc, 'w:u');
          underline.setAttribute('w:val', linkUnderlineOf(parser));
          rPr.appendChild(underline);
        }
        if (seg.underline && seg.linkUrl === undefined) {
          const underline = createWordElement(doc, 'w:u');
          underline.setAttribute('w:val', 'single');
          rPr.appendChild(underline);
        }
        if (seg.vertAlign) {
          const align = createWordElement(doc, 'w:vertAlign');
          align.setAttribute('w:val', seg.vertAlign);
          rPr.appendChild(align);
        }
        sortChildrenBySchema(rPr, RPR_CHILD_ORDER);
        run.appendChild(rPr);
      }
      appendRunText(run, seg.br ? '\n' : nlToSpace(seg.text));
      return run;
    };
    const contentEls: Element[] = [];
    // A formula stands as its source until the note marks are placed, so that their offsets, counted with the source, fit.
    const formulas: Array<[Element, Element]> = [];
    for (const seg of spans) {
      if (seg.text.length === 0) continue;
      if (seg.math) {
        try {
          assertSafeLatex(seg.text);
          const math = latexToOmmlElement(doc, seg.text);
          const probe = createWordElement(doc, 'w:p');
          probe.appendChild(math.cloneNode(true));
          assertValidConvertedParagraph(probe);
          const source = createWordElement(doc, 'w:r');
          appendRunText(source, `\\(${seg.text}\\)`);
          formulas.push([source, math]);
          contentEls.push(source);
        } catch (err) {
          const raw = err instanceof Error ? err.message : String(err);
          const msg = raw.replace(/^\[?E_VALIDATION\]?:?\s*/, '');
          throw new Error(
            `E_VALIDATION: line ${seg.line ?? 1}: ${msg}${/Remedy:/.test(msg) ? '' : ' Remedy: remove or simplify the math.'}`
          );
        }
        continue;
      }
      if (seg.linkUrl === undefined) {
        contentEls.push(buildRun(seg));
        continue;
      }
      const url = seg.linkUrl;
      // H3 external-rel allowlist (defense in depth behind validateLinkUrl,
      // which already rejects dangerous schemes): the decision is recorded
      // on the xxe-guard audit trail whether allowed or refused.
      const relDecision = auditExternalRelTarget(url);
      if (!relDecision.allowed) {
        throw new Error(
          `E_VALIDATION: line 1: link scheme '${relDecision.scheme}' is not allowed. Remedy: use http, https, mailto, ftp, tel, sms, or a relative address.`
        );
      }
      const relId = allocateSafeHyperlinkRId(liveAst as never);
      liveAst.relationships[relId] = { type: HYPERLINK_REL_TYPE, target: url, targetMode: 'External' };
      try {
        const zipAdapter = docParser.getZipAdapter();
        const relsPath = 'word/_rels/document.xml.rels';
        if (zipAdapter.hasFile(relsPath)) {
          const relsRaw = zipAdapter.readText(relsPath);
          const relsDoc = new DOMParser().parseFromString(relsRaw, 'text/xml');
          const relsEl = relationshipsRoot(relsDoc);
          if (relsEl) {
            const rel = createRelationshipElement(relsDoc);
            rel.setAttribute('Id', relId);
            rel.setAttribute('Type', HYPERLINK_REL_TYPE);
            rel.setAttribute('Target', url);
            rel.setAttribute('TargetMode', 'External');
            relsEl.appendChild(rel);
            zipAdapter.writeText(relsPath, new XMLSerializer().serializeToString(relsDoc));
          }
        }
      } catch (err: unknown) {
        throw new Error(
          `E_VALIDATION: line 1: link relationship write failed (${err instanceof Error ? err.message : String(err)}). Remedy: retry the compose.`
        );
      }
      const hyperlink = createWordElement(doc, 'w:hyperlink');
      hyperlink.setAttribute('r:id', relId);
      hyperlink.setAttribute('w:history', '1');
      hyperlink.appendChild(buildRun(seg));
      contentEls.push(hyperlink);
    }
    const refSibs = keptFootRefs;
    for (const el of refSibs) {
      if (el.parentNode === para) para.removeChild(el);
    }
    if (keptBox) {
      const tab = createWordElement(doc, 'w:r');
      tab.appendChild(createWordElement(doc, 'w:tab'));
      para.appendChild(tab);
    }
    for (const el of contentEls) para.appendChild(el);

    const noteOps = operations.filter(
      (o) => (o.action === 'footnote' || o.action === 'endnote') && (o as { anchor?: string }).anchor === id
    );
    for (let i = 0; i < refSibs.length; i++) {
      const refEl = refSibs[i];
      const op = noteOps[i] as { offset?: number } | undefined;
      insertRunAtOffset(para, refEl, op?.offset, () => takeRevisionId(ast as unknown as { nextChangeId: number }));
      const around = marksAround.get(refEl);
      for (const start of around?.before ?? []) refEl.parentNode?.insertBefore(start, refEl);
      for (const end of [...(around?.after ?? [])].reverse()) refEl.parentNode?.insertBefore(end, refEl.nextSibling);
    }
    for (const [source, math] of formulas) source.parentNode?.replaceChild(math, source);
    if (formulas.length > 0) anchorLoneFormula(node.xml as Element);
    node.version += 1;
  }
}

/** Sets the indent of check box items and of the blocks under a list item to the level that the document's list definition gives. */
function applyListIndents(ast: DocumentAST, operations: Operation[]): void {
  const numbering = new NumberingManipulator(ast);
  const nodes = new Map(ast.sections.flatMap((section) => section.nodes.map((node) => [node.id, node] as const)));
  for (const op of operations) {
    const rec = op as unknown as { id?: string; params?: { mdListIndent?: { depth: number; kind: 'bullet' | 'numbered'; box: boolean }; codeBlock?: boolean } };
    const at = rec.params?.mdListIndent;
    const node = at && rec.id ? nodes.get(rec.id) : undefined;
    const paragraph = node?.xml as Element | undefined;
    const pPr = paragraph ? Array.from(paragraph.childNodes).find((k) => (k as Element).tagName === 'w:pPr') as Element | undefined : undefined;
    if (!at || !node || !paragraph) continue;
    const doc = paragraph.ownerDocument as Document;
    const properties = pPr ?? (paragraph.insertBefore(createWordElement(doc, 'w:pPr'), paragraph.firstChild) as Element);
    let ind = Array.from(properties.childNodes).find((k) => (k as Element).tagName === 'w:ind') as Element | undefined;
    if (!ind) {
      ind = createWordElement(doc, 'w:ind');
      properties.appendChild(ind);
      sortChildrenBySchema(properties, PPR_CHILD_ORDER);
    }
    const level = numbering.levelIndent(at.kind, at.depth);
    // A code block keeps its own step in from the text of the item.
    const extra = rec.params?.codeBlock ? Number(ind.getAttribute('w:left') ?? 0) : 0;
    ind.setAttribute('w:left', String(level.left + extra));
    if (at.box) ind.setAttribute('w:hanging', String(level.hanging));
    node.version += 1;
  }
}

/**
 * Strict schema check for compiled Markdown operations. The span segments a
 * callout carries in params (`mdTitleSpans`, `mdBodySpans`) are compose
 * internal (rebuilt into runs after the batch), not part of the public
 * callout op, so the check sees each op without them.
 */
export function validateComposedOperations(operations: Operation[]): void {
  validateOperationsStrict(
    operations.map((op) => {
      const rec = op as unknown as Record<string, unknown>;
      const params = rec['params'] as Record<string, unknown> | undefined;
      if (!params || (rec['action'] !== 'callout' && !('mdListIndent' in params) && !('mdCells' in params) && !('mdText' in params) && !('mdMark' in params))) return op;
      const { mdTitleSpans: _t, mdBodySpans: _b, mdListIndent: _i, mdCells: _c, mdText: _m, mdMark: _k, ...publicParams } = params;
      void _t;
      void _b;
      void _i;
      void _c;
      void _m;
      void _k;
      const { params: _p, ...rest } = rec;
      void _p;
      return (Object.keys(publicParams).length > 0 ? { ...rest, params: publicParams } : rest) as unknown as Operation;
    })
  );
}

/**
 * Builds content from Markdown and adds it to an open document. It applies the content with `executeBatch`, in chunks that fit the limit on operations.
 * It only appends, except that a blank new template has its two placeholder paragraphs removed once the new content is in. A mistake in the input throws before anything is written.
 */
export async function composeDocument(
  parser: DocxParser,
  markdown: string,
  options?: ComposeOptions
): Promise<ExecutionResult> {
  if (!parser || typeof parser.getAST !== 'function') {
    throw new Error(
      'E_VALIDATION: line 1: composeDocument needs an open document parser. Remedy: open a document first, then compose into it.'
    );
  }
  const liveAst = await parser.getAST();
  const idPrefix = options?.idPrefix ?? nextComposeIdPrefix(liveAst);
  if ((options as { template?: unknown } | undefined)?.template !== undefined) {
    throw new Error(
      'E_VALIDATION: line 1: compose has no template option: the template is chosen when the document is created. ' +
        'Remedy: leave template out; to start from a template, create the document with it (create --template, new_document template, Document.create({ template })) and compose into that.'
    );
  }
  if (options?.anchor !== undefined) options = { ...options, anchor: resolveTableSelector(liveAst, options.anchor) };
  if (options?.position !== undefined && options.anchor === undefined) {
    throw new Error(
      'E_VALIDATION: line 1: position needs an anchor. Remedy: pass anchor (a node id, start or end) together with position, or omit position to append at the end.'
    );
  }
  if (options?.anchor !== undefined && anchorAliasOf(options.anchor) === null) {
    const known = liveAst.sections.some((section) => section.nodes.some((node) => node.id === options.anchor));
    if (!known) {
      throw new Error(
        `E_VALIDATION: line 1: anchor '${options.anchor}' is not a node of this document. Remedy: pass a node id from inspect_document, or start or end.`
      );
    }
  }
  // Front matter names what goes into the placeholders; the rest is the body. Its lines stay as empty ones, so that errors keep their line numbers.
  const front = readFrontMatter(markdown);
  if (front) markdown = front.body;
  // Front matter and nothing else fills the fields and leaves the sample body for a later compose.
  const onlyFields = front !== null && front.body.trim() === '';
  const replaceBody = options?.body !== undefined;
  if (replaceBody && options?.body !== 'replace') {
    throw new Error('E_VALIDATION: line 1: body must be "replace". Remedy: pass body: "replace" to remove the sample body of a template, or leave body out.');
  }
  if (replaceBody && options?.anchor !== undefined) {
    throw new Error(
      'E_VALIDATION: line 1: anchor and body "replace" cannot be used together: one adds at a place, the other replaces the sample body. ' +
        'Remedy: leave anchor out to replace the sample body, or leave body out to add at the anchor.'
    );
  }
  const styleGuide = resolveComposeStyleGuide(options?.styleGuide);
  // What may be replaced is decided now, before anything is compiled or written. A designed template is replaced only when
  // its shipped manifest says the placeholder body is untouched; a blank document only when it is one empty paragraph.
  // Nothing is replaced when the caller chose an anchor.
  const seedPlan: TemplateSeedPlan = options?.anchor === undefined && !onlyFields ? planTemplateSeed(parser, { replaceEdited: replaceBody }) : { kind: 'ordinary' };
  // A person asked for the sample body to be replaced: when there is none to replace, say so before anything is written rather than append.
  if (replaceBody && seedPlan.kind !== 'replace' && !(seedPlan.kind === 'ordinary' && loneEmptyParagraphIds(parser) !== null)) {
    const why =
      seedPlan.kind === 'ordinary'
        ? 'this document has no sample body of a built-in template.'
        : seedPlan.reason === 'TEMPLATE_ALREADY_COMPOSED'
          ? `the ${seedPlan.template} template already received content, so its sample body is gone.`
          : seedPlan.message;
    throw new Error(`E_VALIDATION: line 1: nothing to replace: ${why} Remedy: leave body "replace" (--replace-body) out to add the content to the document.`);
  }
  const templatePlan = seedPlan.kind === 'replace' ? seedPlan : null;
  let composeMarkdown = markdown;
  let slotTitle: string | null = null;
  let slotSubtitle: string | null = null;
  // With a title in the front matter, a leading # stays a heading of the body.
  if (templatePlan?.slot && !front?.values.get('title')) {
    const split = splitLeadingTitle(markdown);
    if (split) {
      slotTitle = split.title;
      // Empty lines stand for the lines taken, so an error names the line of the text the caller wrote.
      const keepLines = (rest: string, from: string): string => '\n'.repeat(from.slice(0, from.length - rest.length).split('\n').length - 1) + rest;
      composeMarkdown = keepLines(split.rest, markdown);
      // The italic line under the title is the subtitle: the template's slot when it has one, else a Subtitle paragraph under the title.
      if (templatePlan.subtitleSlot && !front?.values.get('subtitle')) {
        const under = splitLeadingSubtitle(composeMarkdown);
        if (under) {
          slotSubtitle = under.subtitle;
          composeMarkdown = keepLines(under.rest, composeMarkdown);
        }
      }
    }
  }
  // A heading that is the whole input fills the title and leaves no body content: the placeholder body is removed and nothing
  // takes its place. Any other input must hold at least one block, and compile says so when it does not.
  const titleOnly = slotTitle !== null && composeMarkdown.trim() === '';
  // What the template's design keeps (see template-profile.ts).
  const profile = templatePlan ? profileOf(templatePlan.template) : {};
  // The first chapter heading of the template stays unless the Markdown brings its own, or there is no body to put under it.
  let keptHeadingId: string | null = null;
  if (templatePlan && profile.keepLeadingHeading && !titleOnly && !opensWithChapterHeading(composeMarkdown)) {
    const first = templatePlan.regionIds[0];
    const node = first === undefined ? undefined : parser.getNode(first);
    if (node && paragraphStyleOf(node) === 'Heading1') keptHeadingId = first;
  }
  // An image has to fit the text area of the section that it lands in: the section of the anchor, or the last section when the blocks are appended.
  const landsAfter = templatePlan?.anchorId ?? options?.anchor;
  const landing = (landsAfter !== undefined && anchorAliasOf(landsAfter) === null ? locateNode(liveAst.sections, landsAfter)?.section : undefined)
    ?? (landsAfter !== undefined && anchorAliasOf(landsAfter) === 'start' ? liveAst.sections[0] : lastSection(liveAst.sections));
  const contentBox = landing?.pageSetup ? contentBoxOf(landing.pageSetup) : undefined;
  const { operations, warnings: compileWarnings } = titleOnly || onlyFields
    ? { operations: [] as Operation[], warnings: [] as string[] }
    : compileMarkdownDetailed(composeMarkdown, {
        idPrefix,
        ...(templatePlan ? { anchor: templatePlan.anchorId, position: 'after' as const } : {}),
        ...(templatePlan === null && options?.anchor !== undefined ? { anchor: options.anchor } : {}),
        ...(templatePlan === null && options?.position !== undefined ? { position: options.position } : {}),
        allowedDir: options?.allowedDir,
        ...(options?.moreAllowedDirs ? { moreAllowedDirs: options.moreAllowedDirs } : {}),
        ...(options?.styleGuide !== undefined ? { styleGuide: options.styleGuide } : {}),
        ...(options?.dollarMath ? { dollarMath: true } : {}),
        ...(contentBox ? { contentBox } : {}),
        // The first # filled the title slot, so the next level down is the top of the body.
        ...(slotTitle !== null ? { headingShift: 1, underSlotTitle: true } : {}),
        ...(profile.bodyStyle ? { bodyStyle: profile.bodyStyle } : {}),
      });
  if (!titleOnly && !onlyFields) validateComposedOperations(operations);
  options?.onOperations?.(operations);
  refuseUnconvertibleMath(parser.getDocumentDom(), operations);
  // A quote is written in the Quote paragraph style; an opened document that lacks the style gets it first.
  if (operations.some((op) => op.action === 'namedStyle' && (op as { styleName?: string }).styleName === QUOTE_STYLE_ID)) {
    ensureQuoteStyle(parser.getStylesDom());
  }

  const chunkSize =
    options?.chunkSize !== undefined ? Math.floor(options.chunkSize) : ENGINE_MAX_OPS;
  if (!Number.isInteger(chunkSize) || chunkSize < 1 || chunkSize > ENGINE_MAX_OPS) {
    throw new Error(
      `E_VALIDATION: line 1: chunkSize must be an integer in [1, ${ENGINE_MAX_OPS}]. Remedy: omit chunkSize or pass a value inside that range.`
    );
  }

  const ast = liveAst;
  // Images and tables are sized to the narrowest column; tell the caller when the columns are not all one width.
  const columnNotes: string[] = [];
  if (/!\[[^\]]*\]\(|^\s*\|?\s*:?-{3,}/m.test(composeMarkdown)) {
    const note = columnLayoutNote(landing?.pageSetup, 'Images and tables in this content');
    if (note) columnNotes.push(note);
  }
  // Seed-skip capture runs after compile+validate (so input errors still
  // throw with zero writes) but before any batch mutates the document.
  // A caller who names an anchor asked for an append: the blank paragraph stays, and so does its id.
  const blankSeedIds = templatePlan ? templatePlan.regionIds.filter((id) => id !== keptHeadingId) : seedPlan.kind === 'ordinary' && options?.anchor === undefined && !onlyFields ? (loneEmptyParagraphIds(parser) ?? emptyParagraphAfterCover(liveAst)) : null;
  // Whole-package snapshot (every zip entry including relationships), so a
  // later rewind leaves no orphan rels or media behind. The narrower
  // document-only snapshot cannot cover hyperlink rels minted during span
  // splitting.
  let preBatchSnapshot: Map<string, Buffer> | null = null;
  try {
    if (typeof parser.capturePackageSnapshot === 'function') {
      preBatchSnapshot = parser.capturePackageSnapshot();
    }
  } catch { preBatchSnapshot = null; }
  const engine = new OperationEngine(ast, parser, styleGuide ? { styleGuide, guideHeadingStyles: options?.styleGuide !== undefined } : undefined);
  const madeNothing = (): string[][] => operations.map(() => []);
  const idsBefore = new Set((ast as unknown as DocumentAST).sections.flatMap((section) => section.nodes.map((node) => node.id)));
  const aggregate: ExecutionResult = {
    success: true,
    appliedCount: 0,
    errors: [],
    rollbackTriggered: false,
    skippedIds: [],
    createdByOperation: operations.map(() => []),
    warnings: [...compileWarnings, ...columnNotes, ...(seedPlan.kind === 'append' ? [`${seedPlan.reason}: ${seedPlan.message}`] : [])],
    revisionsPending: 0,
    possiblyStaleBodyRefs: [],
    ...(seedPlan.kind === 'ordinary' ? {} : { sampleBody: seedPlan.kind === 'replace' ? ('replaced' as const) : ('appended' as const) }),
  };

  // Labels and references wait until the runs are written from their spans below, which would drop a field or a bookmark made before.
  const waits = (op: Operation): boolean => op.action === 'field' && ['insertRef', 'setLabel'].includes(String((op as { operation?: unknown }).operation));
  const later = operations.filter(waits);
  const now = operations.filter((op) => !waits(op));
  let base = 0;
  const placeOf = new Map(operations.map((op, index) => [op, index]));
  for (let start = 0; start < now.length; start += chunkSize) {
    const chunk = now.slice(start, start + chunkSize);
    const result = await engine.executeBatch({ operations: chunk, sequential: true, keepIds: true });
    chunk.forEach((op, at) => { aggregate.createdByOperation[placeOf.get(op) as number] = result.createdByOperation[at] ?? []; });
    aggregate.appliedCount += result.appliedCount;
    for (const entry of result.errors) {
      aggregate.errors.push({
        ...entry,
        operationIndex: entry.operationIndex >= 0 ? base + entry.operationIndex : entry.operationIndex,
      });
    }
    for (const warning of result.warnings) {
      // The text of a composed paragraph is Markdown that is turned into runs and formulas after the batch.
      if (!aggregate.warnings.includes(warning) && !warning.includes(LITERAL_FORMULA_WARNING)) aggregate.warnings.push(warning);
    }
    for (const id of result.skippedIds) {
      if (!aggregate.skippedIds.includes(id)) aggregate.skippedIds.push(id);
    }
    for (const ref of result.possiblyStaleBodyRefs) {
      if (!aggregate.possiblyStaleBodyRefs.some((entry) => entry.nodeId === ref.nodeId)) {
        aggregate.possiblyStaleBodyRefs.push(ref);
      }
    }
    aggregate.revisionsPending = result.revisionsPending;
    if (result.revisionsRemedy !== undefined) aggregate.revisionsRemedy = result.revisionsRemedy;
    else delete aggregate.revisionsRemedy;
    if (!result.success) {
      aggregate.success = false;
      aggregate.rollbackTriggered = result.rollbackTriggered;
      break;
    }
    base += chunk.length;
  }
  if (!aggregate.success) {
    // A failed compose changes nothing: a chunk that failed rolled itself back, so bring back the chunks before it too.
    if (aggregate.appliedCount > 0 && preBatchSnapshot !== null) {
      try {
        parser.restorePackageSnapshot(preBatchSnapshot);
        aggregate.appliedCount = 0;
        aggregate.rollbackTriggered = true;
        aggregate.createdByOperation = madeNothing();
      } catch { /* restore best effort */ }
    }
    return aggregate;
  }
  if (blankSeedIds !== null) {
    // Pristine blank template: remove the two seed placeholders now that the
    // composed chunks hold the new content. Deletion runs last so the first
    // insert always has a live `end` anchor, and composed nodes keep the
    // document non-empty throughout. appliedCount intentionally counts only
    // composed ops (deletion is cleanup, not content); warnings, skipped
    // ids, stale refs, and revision counts from the delete merge into the
    // aggregate so delete-side advisories are never dropped.
    const seedCleanup = await engine.executeBatch({
      operations: [{ action: 'delete', target: blankSeedIds } as Operation],
      sequential: true,
      keepIds: true,
    });
    const mergeSeedCleanupMeta = (): void => {
      for (const warning of seedCleanup.warnings ?? []) {
        if (!aggregate.warnings.includes(warning)) aggregate.warnings.push(warning);
      }
      for (const id of seedCleanup.skippedIds ?? []) {
        if (!aggregate.skippedIds.includes(id)) aggregate.skippedIds.push(id);
      }
      for (const ref of seedCleanup.possiblyStaleBodyRefs ?? []) {
        if (!aggregate.possiblyStaleBodyRefs.some((entry) => entry.nodeId === ref.nodeId)) {
          aggregate.possiblyStaleBodyRefs.push(ref);
        }
      }
      aggregate.revisionsPending = seedCleanup.revisionsPending;
      if (seedCleanup.revisionsRemedy !== undefined) aggregate.revisionsRemedy = seedCleanup.revisionsRemedy;
      else delete aggregate.revisionsRemedy;
    };
    let seedsGone = seedCleanup.success;
    if (seedsGone) {
      try {
        const liveIds = new Set(
          (parser.getStructuralSummary().nodes ?? []).map((node) => node.id)
        );
        seedsGone = blankSeedIds.every((id) => !liveIds.has(id));
      } catch {
        seedsGone = false;
      }
    }
    if (!seedsGone) {
      try {
        if (preBatchSnapshot !== null) {
          parser.restorePackageSnapshot(preBatchSnapshot);
        }
      } catch { /* restore best effort */ }
      // Restore rewinds the composed chunks as well, so the count returns
      // to zero: nothing from this call survives. Delete-side revision and
      // advisory metadata still merges so the failure envelope keeps it.
      aggregate.appliedCount = 0;
      aggregate.createdByOperation = madeNothing();
      mergeSeedCleanupMeta();
      aggregate.success = false;
      aggregate.rollbackTriggered = true;
      for (const entry of seedCleanup.errors) {
        aggregate.errors.push({ ...entry, operationIndex: -1 });
      }
      if (seedCleanup.errors.length === 0) {
        aggregate.errors.push({
          operationIndex: -1,
          error: 'Seed placeholder removal did not take effect.',
          hint: 'Retry the compose; when the blank seeds persist, delete them with a delete batch first, then compose.',
        });
      }
      return aggregate;
    }
    mergeSeedCleanupMeta();
  }
  if (templatePlan) {
    // The placeholder body is gone and the composed content stands in its place: fill the title slot, drop the boundary
    // bookmarks and mark the template as composed so a second compose appends. A failure rewinds the whole compose.
    try {
      if (slotTitle !== null && templatePlan.slot) fillSlot(templatePlan.slot, slotTitle);
      if (slotSubtitle !== null && templatePlan.subtitleSlot) fillSlot(templatePlan.subtitleSlot, slotSubtitle);
      if (profile.headingNumbering !== undefined) {
        // Composed Heading 1 and Heading 2 join the template's numbered heading list.
        for (const op of operations) {
          const named = op as { action: string; operation?: string; styleName?: string; target?: string };
          if (named.action !== 'namedStyle' || named.operation !== 'apply' || typeof named.target !== 'string') continue;
          const level = named.styleName === 'Heading1' ? 0 : named.styleName === 'Heading2' ? 1 : -1;
          const node = level < 0 ? undefined : parser.getNode(named.target);
          if (node) joinHeadingList(node, profile.headingNumbering, level);
        }
      }
      removeBoundaries(templatePlan);
      // The Contents page: built from the headings now, in this transaction. A body with no heading gets the sentence that says how to build it.
      const contents = findTemplateContents(ast);
      if (contents && !titleOnly && (templatePlan !== null || contents.waiting)) {
        // The field is marked dirty, so Word asks to update the fields on its own; the settings of the template stay as they were.
        const settingsBefore = parser.getZipAdapter().readTextOrNull('word/settings.xml');
        const noHeading = (errors: Array<{ error: string }>): boolean => errors.every((e) => /needs at least one heading/.test(e.error));
        let built = await engine.executeBatch({ operations: rebuildContentsOperations(contents), sequential: true, keepIds: true });
        if (!built.success && noHeading(built.errors) && !contents.waiting) {
          built = await engine.executeBatch({ operations: rebuildContentsOperations(contents, true), sequential: true, keepIds: true });
        }
        if (built.success && settingsBefore !== null) parser.getZipAdapter().writeText('word/settings.xml', settingsBefore);
        if (!built.success && !noHeading(built.errors)) {
          throw new Error(built.errors.map((e) => e.error).join('; '));
        }
        for (const warning of built.warnings) if (!aggregate.warnings.includes(warning)) aggregate.warnings.push(warning);
      }
      const marker = readTemplateMarker(parser);
      if (marker && marker !== 'invalid') markTemplateComposed(parser, marker);
    } catch (err: unknown) {
      try {
        if (preBatchSnapshot !== null) parser.restorePackageSnapshot(preBatchSnapshot);
      } catch { /* restore best effort */ }
      aggregate.appliedCount = 0;
      aggregate.createdByOperation = madeNothing();
      aggregate.success = false;
      aggregate.rollbackTriggered = true;
      aggregate.errors.push({ operationIndex: -1, error: `Template cleanup failed: ${err instanceof Error ? err.message : String(err)}`, hint: 'Retry the compose; nothing was changed.' });
      return aggregate;
    }
  }
  try {
    applyInlineSpans(parser, ast as never, operations, inlineCodeFont(styleGuide));
    applyListIndents(ast as unknown as DocumentAST, operations);
    for (let start = 0; start < later.length; start += chunkSize) {
      const result = await engine.executeBatch({ operations: later.slice(start, start + chunkSize), sequential: true, keepIds: true });
      if (!result.success) throw new Error(result.errors.find((entry) => entry.operationIndex >= 0)?.error ?? 'a reference could not be written');
      aggregate.appliedCount += result.appliedCount;
      for (const warning of result.warnings) if (!aggregate.warnings.includes(warning) && !warning.includes(LITERAL_FORMULA_WARNING)) aggregate.warnings.push(warning);
    }
  } catch (err: unknown) {
    try {
      if (preBatchSnapshot !== null) {
        parser.restorePackageSnapshot(preBatchSnapshot);
      }
    } catch { /* restore best effort */ }
    const detail = err instanceof Error ? err.message : String(err);
    if (/^E_VALIDATION/.test(detail)) throw err;
    throw new Error(`E_VALIDATION: line 1: inline formatting failed (${detail}). Remedy: simplify bold, italic, code, or link spans and retry.`);
  }
  if (front) {
    const fill = frontMatterFill(parser, ast as unknown as DocumentAST, front.values);
    const filled = fill.operations.length > 0 ? await engine.executeBatch({ operations: fill.operations, sequential: true, keepIds: true }) : null;
    if (filled && !filled.success) {
      if (preBatchSnapshot !== null) parser.restorePackageSnapshot(preBatchSnapshot);
      return { ...aggregate, success: false, appliedCount: 0, createdByOperation: madeNothing(), rollbackTriggered: true, errors: filled.errors.map((entry) => ({ ...entry, operationIndex: -1 })) };
    }
    const unused = fill.unused.filter((name) => !options?.templateVariables?.used.includes(name));
    if (unused.length > 0) {
      const where = options?.templateVariables ? 'the template has no {{name}} and the document no placeholder called' : 'front matter: no placeholder of this document is called';
      aggregate.warnings.push(`${where} ${unused.map((name) => `"${name}"`).join(', ')}, so ${unused.length === 1 ? 'that value is' : 'those values are'} not used.`);
    }
  }
  const variables = options?.templateVariables;
  if (variables && variables.unfilled.length > 0) {
    ensurePlaceholderStyle(parser.getStylesDom());
    // A variable that has the name of a placeholder of the document, such as the client of a cover, is that placeholder: it takes the same
    // label, so that one `fill` reaches every place.
    const hits = listPlaceholders(parser, ast as unknown as DocumentAST);
    const renames: Operation[] = [];
    const names = variables.unfilled.map((name) => {
      const own = `[${name}]`.toLowerCase();
      const label = placeholdersForField(hits.filter((hit) => hit.text.toLowerCase() !== own), name)[0]?.text;
      if (label === undefined) return name;
      renames.push({ action: 'replace', target: 'document', find: `[${name}]`, text: label, all: true, matchCase: false } as unknown as Operation);
      return label.slice(1, -1);
    });
    const renamed = renames.length > 0 ? await engine.executeBatch({ operations: renames, sequential: true, keepIds: true }) : null;
    const marks = renamed && !renamed.success ? [] : placeholderMarkOperations(parser, ast as unknown as DocumentAST, names);
    const marked = renamed && !renamed.success ? renamed : marks.length > 0 ? await engine.executeBatch({ operations: marks, sequential: true, keepIds: true }) : null;
    if (marked && !marked.success) {
      if (preBatchSnapshot !== null) parser.restorePackageSnapshot(preBatchSnapshot);
      return { ...aggregate, success: false, appliedCount: 0, createdByOperation: madeNothing(), rollbackTriggered: true, errors: marked.errors.map((entry) => ({ ...entry, operationIndex: -1 })) };
    }
  }
  // A composed document has real content now, so a title that is still a template placeholder
  // (empty, or the name of a template) is replaced with the first Title or Heading 1. Never touches a real title.
  try {
    const identity = applyDocumentIdentity(ast, parser);
    if (identity.titleSetFrom) aggregate.titleSetFrom = identity.titleSetFrom;
  } catch { /* the properties are advisory; a failure here must not fail the compose */ }
  // The batches above named each other's blocks by the ids they were composed with. Now each new block takes the id of the saved file.
  const named = engine.nameNewBlocks(idsBefore, []);
  for (const made of aggregate.createdByOperation) made.splice(0, made.length, ...made.map((id) => named[id] ?? id));
  for (const ref of aggregate.possiblyStaleBodyRefs) ref.nodeId = named[ref.nodeId] ?? ref.nodeId;
  // What the Markdown did not fill: the cover fields of a template, or a content control without a value. The caller fills them with replace.
  const remaining = listPlaceholders(parser, ast);
  if (remaining.length > 0) aggregate.placeholdersRemaining = remaining;
  // A list definition that compose made or completed lives in the tree only. A document session reads the package again after compose, so
  // write the tree's parts into it here.
  parser.rezip(ast);
  return aggregate;
}
