import { spawn } from 'child_process';
import * as fs from 'fs';
import * as fsp from 'fs/promises';
import * as path from 'path';
import { pathToFileURL } from 'url';
import { DocumentAST } from '../ast';
import { assertWriteTargetNoSymlink, writeFileNoFollow } from '../sandbox/paths';
import { keepForForensics, secureFile, secureMkdtemp } from '../tmp';
import { PreflightError, runPreflightChecks } from './preflight';
import { findOnPath } from '../visual/backend';
import { runPlan } from '../visual/render-plan';
import {
  AUTO_PREFERS_WORD,
  effectiveRendererPreference,
  planRenderers,
  wordBreaker,
  type RendererPreference,
  type RendererReport,
  type RenderPlan,
} from '../visual/renderer-preference';
import {
  analyseReferences,
  buildReferenceReport,
  effectiveAllowNetworkReferences,
  emptyReferenceReport,
  neutraliseReferences,
  removeUpdateFields,
  type ReferenceReport,
} from '../visual/references';
import { findWord, wordDocxToPdf, type WordInstall } from '../visual/word';
import {
  assertLibreOfficeMarkupSupport,
  buildMarkupReport,
  effectiveShowMarkup,
  libreOfficeFilterSpec,
  libreOfficeMarkupWarnings,
  markupFailureError,
  type MarkupReport,
} from '../visual/markup';
import type { VisualTestHooks } from '../visual/provider';
import { hasTableOfContents, renderWithTocCheck, type TocReport } from '../visual/toc-pages';

/**
 * Thrown when a program that the call needs is missing, such as LibreOffice or Poppler for PDF export. `code` is `E_DEPENDENCY`.
 * The message names the program and how to install it.
 */
export class DependencyError extends Error {
  code = 'E_DEPENDENCY';
  constructor(message: string) {
    super(message);
    this.name = 'DependencyError';
  }
}

/**
 * Thrown when LibreOffice could not render the document. `stage` says which run failed, `exitCode` is the process exit code when it is known,
 * and `remedy` says how to repair the document. `code` is `E_RENDER`.
 */
export class RenderError extends Error {
  code = 'E_RENDER';
  taggedDetail: string;
  untaggedDetail: string;
  /** Which render run failed: 'tagged' for a tagged-only failure, 'untagged' for an untagged-only failure, 'both' when both runs failed. */
  stage: 'tagged' | 'untagged' | 'both';
  /** LibreOffice process exit code when parsable from the failure detail. */
  exitCode?: number;
  /** Underlying failure text (the stage detail that best explains the failure). */
  cause?: string;
  /** Document repair hint returned to callers (MCP surfaces this as its remedy). */
  remedy: string;
  constructor(taggedDetail: string, untaggedDetail: string, stage?: 'tagged' | 'untagged' | 'both') {
    super(
      `[E_RENDER] PDF render failed (tagged: ${taggedDetail}; untagged: ${untaggedDetail}). ` +
        `Remedy: repair the document in Word (accept revisions, fix charts/notes) and retry, ` +
        `or export to HTML instead.`
    );
    this.name = 'RenderError';
    this.taggedDetail = taggedDetail;
    this.untaggedDetail = untaggedDetail;
    this.stage =
      stage ?? (taggedDetail && untaggedDetail ? 'both' : taggedDetail ? 'tagged' : untaggedDetail ? 'untagged' : 'both');
    this.exitCode =
      this.stage === 'tagged'
        ? parseLoExitCode(taggedDetail) ?? parseLoExitCode(untaggedDetail)
        : parseLoExitCode(untaggedDetail) ?? parseLoExitCode(taggedDetail);
    this.cause =
      (this.stage === 'tagged' ? taggedDetail || untaggedDetail : untaggedDetail || taggedDetail) || undefined;
    this.remedy =
      'Repair the document in Word (accept revisions, fix charts/notes) and retry, ' +
      'or export to HTML instead.';
  }
}

/** Extract the LibreOffice exit code from a `LibreOffice exited with code N` detail. */
function parseLoExitCode(detail: string): number | undefined {
  const m = /exited with code (\d+)/.exec(detail);
  return m ? Number(m[1]) : undefined;
}

// Re-exported so MCP-layer callers importing from '@attentionform/astra-engine' can run
// preflight and carry its diagnostics without depending on deep paths.
export { PreflightError, runPreflightChecks } from './preflight';
export type { PreflightIssue, PreflightReport } from './preflight';

/**
 * Options for PDF export: the time limit, the LibreOffice program, tagged output, strict checks, the renderer, network references and markup. See each field.
 */
export interface PdfExportOptions {
  timeoutMs?: number;
  binary?: string;
  /** Make a tagged PDF, which is accessible to screen readers. The default is true. */
  tagged?: boolean;
  /** Throw `PreflightError` when the check before the export finds a problem that would make the PDF wrong. The default is false, and a problem is then a warning. */
  strict?: boolean;
  /** DOCX -> PDF program: auto (default), word (Windows only) or libreoffice. Falls back to ASTRA_RENDERER, then auto. */
  renderer?: RendererPreference;
  /**
   * Let the renderer load network locations the document names (default false: such references are retargeted
   * on the temporary copy). An explicit value, including `false`, beats ASTRA_ALLOW_NETWORK_REFERENCES.
   */
  allowNetworkReferences?: boolean;
  /**
   * Draw tracked changes and comments (default false). Falls back to ASTRA_SHOW_MARKUP. Word: the export with
   * markup; LibreOffice: comments in the margin. Pages can be scaled and pagination can change.
   */
  showMarkup?: boolean;
  /**
   * Refuse to write a PDF whose table of contents page numbers are not verified (default false). Only `verified` and
   * `none` pass: a document drawn by Word (`not-checked`) or one whose numbers could not be confirmed (`unverified`)
   * writes nothing and fails with a remedy.
   */
  requireVerifiedToc?: boolean;
  /**
   * @internal Tests only: replace what the machine would report and the PowerShell host.
   */
  testHooks?: VisualTestHooks;
}

/**
 * What a PDF export did besides writing the file: the `path`, and reports on the renderer, the references and the markup.
 */
export interface PdfConversionResult {
  path: string;
  renderer: RendererReport;
  references: ReferenceReport;
  /** Present only when markup was requested: what was asked and what the renderer was told to do. */
  markup?: MarkupReport;
  /** How far the page numbers of the table of contents can be trusted (`none` when the document has none). */
  toc: TocReport;
}

/**
 * LibreOffice PDF filter spec for a tagged or untagged render.
 * The tagged path uses the plain filter (tagged output carries StructTreeRoot
 * + MarkInfo<</Marked true>>, verified on LO 25.2). The untagged path must
 * pass JSON filter data: LibreOffice 25.2 rejects the semicolon form
 * (`SelectPdfVersion=0;UseTaggedPDF=false`) with Unspecified Application Error.
 */
export function pdfFilterSpec(tagged: boolean, extra: { markup?: boolean; destinations?: boolean } = {}): string {
  return libreOfficeFilterSpec(tagged, extra.markup === true, extra.destinations === true);
}

let cachedBackendBinary: string | null | undefined = undefined;

/**
 * Checks if a headless PDF backend (LibreOffice / soffice) is available on the system.
 */
export function getPdfBackendBinary(): string | null {
  if (cachedBackendBinary !== undefined) {
    return cachedBackendBinary;
  }
  // Shared resolver: PATH search (Windows .exe/.com aware), then the
  // standard install folders. Returns an absolute path, so the spawn does
  // not depend on PATH lookup rules of the platform.
  const found = findOnPath('soffice') ?? findOnPath('libreoffice');
  if (found) {
    cachedBackendBinary = found;
    return found;
  }
  cachedBackendBinary = null;
  return null;
}

/**
 * The programs a PDF export may use, in order, for one renderer choice. The export itself and any caller that wants to
 * refuse early (the MCP tool) use this one function, so the two cannot disagree. `word` is only looked up when Word
 * may run at all (a named `word`, or `auto` while it prefers Word), so a LibreOffice-only call never probes the registry.
 */
export function planPdfRenderers(
  rendererPref: RendererPreference,
  options: { binary?: string | null; testHooks?: VisualTestHooks } = {}
): { plan: RenderPlan; word: WordInstall | null } {
  const hooks: VisualTestHooks = options.testHooks ?? {};
  const platform = hooks.platform ?? process.platform;
  const binary = options.binary === undefined ? getPdfBackendBinary() : options.binary;
  const wordMayRun = rendererPref === 'word' || (rendererPref === 'auto' && (hooks.autoPrefersWord ?? AUTO_PREFERS_WORD));
  const word: WordInstall | null = wordMayRun && platform === 'win32' ? (hooks.word !== undefined ? hooks.word : findWord()) : null;
  const plan = planRenderers(rendererPref, {
    platform,
    word: word !== null,
    libreoffice: Boolean(binary),
    wordUsable: !wordBreaker.isOpen(),
    autoPrefersWord: hooks.autoPrefersWord,
  });
  return { plan, word };
}

/**
 * True when a program that can draw a PDF from a .docx is installed. Use it to decide whether to offer PDF export.
 * `getVisualBackendStatus()` says which programs were found, and which are missing.
 */
export function hasPdfBackend(): boolean {
  return getPdfBackendBinary() !== null;
}

export const hasExportPdfBackend = hasPdfBackend;

export function resetPdfBackendCache(): void {
  cachedBackendBinary = undefined;
}

export function setPdfBackendBinaryForTesting(bin: string | null): void {
  cachedBackendBinary = bin;
}

/**
 * Converts a raw .docx buffer into a PDF file on disk and returns its path.
 * See `convertDocxToPdfDetailed` for the behaviour and for what else a conversion reports.
 */
export async function convertDocxToPdf(
  docxBuffer: Buffer,
  outPdfPath: string,
  options?: PdfExportOptions
): Promise<string> {
  return (await convertDocxToPdfDetailed(docxBuffer, outPdfPath, options)).path;
}

/**
 * Converts a raw .docx buffer into a PDF file on disk and says how.
 * Uses Word or headless LibreOffice. `auto` (the default) is Word on Windows when it is installed, with LibreOffice as
 * the fallback if Word fails, and LibreOffice everywhere else; `renderer: 'word'` or `'libreoffice'` names one and never
 * falls back. `binary` only says where LibreOffice is; it does not choose LibreOffice, so pass `renderer: 'libreoffice'`
 * to force it on a Windows machine that has Word.
 * It checks the document first. By default a problem is a warning; with `strict: true` a problem that would make the PDF wrong throws `PreflightError`.
 * A network reference, such as a linked image or template, is retargeted on the copy that is drawn, unless `allowNetworkReferences` is true. The source bytes never change.
 * With LibreOffice, a failed render is tried once more without tags, and when both fail it throws `RenderError` (`E_RENDER`). A Word failure throws `WordRenderError`, with `code`, `remedy` and `failureClass` set.
 * It throws `DependencyError` (`E_DEPENDENCY`) when no renderer is installed.
 */
export async function convertDocxToPdfDetailed(
  docxBuffer: Buffer,
  outPdfPath: string,
  options?: PdfExportOptions
): Promise<PdfConversionResult> {
  const hooks: VisualTestHooks = options?.testHooks ?? {};
  // Choices first: an invalid value fails loudly before anything runs.
  const rendererPref = effectiveRendererPreference(options?.renderer);
  const allowRefs = effectiveAllowNetworkReferences(options?.allowNetworkReferences);
  const showMarkup = effectiveShowMarkup(options?.showMarkup);

  const binary = options?.binary || getPdfBackendBinary();
  const { plan, word } = planPdfRenderers(rendererPref, { binary, testHooks: hooks });
  if (plan.engines.length === 0) {
    throw new DependencyError(
      (rendererPref === 'libreoffice'
        ? `[E_DEPENDENCY] Headless PDF export requires LibreOffice ('libreoffice' or 'soffice') because renderer "libreoffice" was chosen, and it was not found. `
        : `[E_DEPENDENCY] Headless PDF export needs Microsoft Word (Windows) or LibreOffice ('libreoffice' or 'soffice'), and neither was found. `) +
      `Please install LibreOffice:\n` +
      `  Debian/Ubuntu: sudo apt install libreoffice\n` +
      `  Fedora/RHEL:   sudo dnf install libreoffice\n` +
      `  macOS:         brew install --cask libreoffice\n` +
      `  Windows:       winget install TheDocumentFoundation.LibreOffice (or install Microsoft Word 2010 or later)\n` +
      `ASTra also looks in the standard install folders (for example C:\\Program Files\\LibreOffice\\program ` +
      `and /Applications/LibreOffice.app/Contents/MacOS).`
    );
  }

  const preflight = runPreflightChecks(docxBuffer);
  for (const w of preflight.warnings) {
    process.stderr.write(`[preflight] warning ${w.code}: ${w.message}\n`);
  }
  for (const b of preflight.blockers) {
    process.stderr.write(`[preflight] blocker ${b.code}: ${b.message}\n`);
  }
  if ((options?.strict ?? false) && preflight.blockers.length > 0) {
    throw new PreflightError(preflight.blockers);
  }

  // Network references: retargeted on the render copy unless allowed. Failing to check fails the export
  // (fail closed); in allowed mode the scan only reports, so its failure is not fatal.
  let renderBytes = docxBuffer;
  let references: ReferenceReport;
  if (allowRefs) {
    try {
      references = buildReferenceReport(true, analyseReferences(docxBuffer, { mutate: false }));
    } catch {
      references = { ...emptyReferenceReport(true), scanFailed: true };
    }
  } else {
    const neutralised = neutraliseReferences(docxBuffer);
    renderBytes = neutralised.docx;
    references = buildReferenceReport(false, neutralised);
  }
  renderBytes = removeUpdateFields(renderBytes);
  const hasToc = hasTableOfContents(renderBytes);
  const requireVerifiedToc = options?.requireVerifiedToc === true;

  // Failure dirs are staged (not yet logged as forensics) so a successful render by any engine or filter
  // leaves no temp dirs behind.
  const staged: string[] = [];
  try {
    const run = await runPlan(
      plan.engines,
      { canFallBack: plan.canFallBack, auto: plan.requested === 'auto' },
      async (engine): Promise<ExportStep & { toc: TocReport }> => {
        if (engine === 'word') {
          // Word calculates its own fields; ASTra cannot say what it printed. Nothing is written when that is not enough.
          if (hasToc && requireVerifiedToc) throw tocNotVerifiedError({ status: 'not-checked' });
          const step = await convertWithWord(renderBytes, outPdfPath, options, staged, hooks, showMarkup);
          return { ...step, toc: { status: hasToc ? 'not-checked' : 'none' } };
        }
        return convertWithLibreOfficeToc(renderBytes, outPdfPath, options, binary as string, staged, showMarkup, hooks, hasToc, requireVerifiedToc);
      },
      { word: wordBreaker }
    );
    for (const dir of staged) {
      await removeStagedDir(dir);
    }
    const renderer: RendererReport = {
      requested: plan.requested,
      used: run.used,
      ...(run.used === 'word' && word ? { version: word.version } : {}),
      ...(run.fallbackFrom ? { fallbackFrom: run.fallbackFrom, fallbackReason: run.fallbackReason } : {}),
    };
    return { path: run.value.path, renderer, references, toc: run.value.toc, ...(showMarkup ? { markup: buildMarkupReport(run.used, run.value.markupWarnings) } : {}) };
  } catch (err: unknown) {
    for (const dir of staged) {
      keepForForensics(dir, 'PDF export failed');
    }
    throw err;
  }
}

/** LibreOffice: tagged render, retried once untagged; both failing is a structured RenderError. */
async function convertWithLibreOffice(
  docxBuffer: Buffer,
  outPdfPath: string,
  options: PdfExportOptions | undefined,
  binary: string,
  staged: string[],
  markup: boolean,
  destinations = false
): Promise<ExportStep> {
  if (markup) return convertWithLibreOfficeMarkup(docxBuffer, outPdfPath, options, binary, staged, destinations);
  return { path: await convertWithLibreOfficePlain(docxBuffer, outPdfPath, options, binary, staged, destinations) };
}

/**
 * The error of a table of contents whose page numbers are not verified, when `requireVerifiedToc` was set. Nothing is
 * written. `failureClass: 'request'` keeps it from opening the circuit breaker of the renderer that could not do it.
 */
export function tocNotVerifiedError(toc: TocReport): Error & { code: string; remedy: string; failureClass: 'request'; toc: TocReport } {
  const what =
    toc.status === 'not-checked'
      ? 'Word drew the file and calculates its own page numbers, so ASTra cannot check them'
      : `the page numbers of the table of contents could not be confirmed${toc.reason ? ` (${toc.reason})` : ''}`;
  const remedy =
    toc.status === 'not-checked'
      ? "Export with the LibreOffice renderer (renderer: 'libreoffice', or --renderer libreoffice), which checks the numbers, or drop requireVerifiedToc (--require-verified-toc)."
      : 'Fix the entries named in the report (a heading the entry links to, a settled layout), or drop requireVerifiedToc (--require-verified-toc) to accept the numbers as they are.';
  const named = (toc.entries ?? []).slice(0, 3).map((e) => `"${e.entry}": ${e.problem}`);
  const entries = named.length ? ` Entries: ${named.join('; ')}${(toc.entries?.length ?? 0) > 3 ? `; and ${(toc.entries?.length ?? 0) - 3} more` : ''}.` : '';
  return Object.assign(new Error(`E_VALIDATION: PDF not written: ${what}.${entries}`), { code: 'E_VALIDATION', remedy, failureClass: 'request' as const, toc });
}

/**
 * LibreOffice with the table-of-contents check: a document with a table of contents is drawn until the page numbers it
 * holds are the pages of its headings (at most three draws), and the last PDF is written. A document without one is
 * drawn once, as before. With `requireVerified`, a result other than `verified` writes nothing.
 */
async function convertWithLibreOfficeToc(
  docxBuffer: Buffer,
  outPdfPath: string,
  options: PdfExportOptions | undefined,
  binary: string,
  staged: string[],
  markup: boolean,
  hooks: VisualTestHooks,
  hasToc: boolean,
  requireVerified: boolean
): Promise<ExportStep & { toc: TocReport }> {
  if (!hasToc) return { ...(await convertWithLibreOffice(docxBuffer, outPdfPath, options, binary, staged, markup)), toc: { status: 'none' } };
  const dir = secureMkdtemp('astra-pdf-toc-');
  let pass = 0;
  let markupWarnings: string[] | undefined;
  try {
    const { pdf, toc } = await renderWithTocCheck(
      docxBuffer,
      async (bytes, { destinations }) => {
        const out = path.join(dir, `pass-${(pass += 1)}.pdf`);
        const step = await convertWithLibreOffice(bytes, out, options, binary, staged, markup, destinations);
        markupWarnings = step.markupWarnings;
        return fsp.readFile(out);
      },
      { readLayout: hooks.tocLayoutReader }
    );
    if (requireVerified && toc.status !== 'verified') throw tocNotVerifiedError(toc);
    const final = path.join(dir, 'final.pdf');
    await fsp.writeFile(final, pdf);
    return { path: await copyOutPdf(final, outPdfPath), toc, ...(markupWarnings ? { markupWarnings } : {}) };
  } finally {
    try {
      await fsp.rm(dir, { recursive: true, force: true });
    } catch {
      keepForForensics(dir, 'could not remove tmp dir after the table-of-contents check');
    }
  }
}

/**
 * With markup: one render with the margin-comments option, at the requested tagging. The option is only sent to a
 * tested LibreOffice version. A failure is never retried silently without the option; one diagnostic render without
 * it (its output is discarded) lets the error say what this call showed.
 */
async function convertWithLibreOfficeMarkup(
  docxBuffer: Buffer,
  outPdfPath: string,
  options: PdfExportOptions | undefined,
  binary: string,
  staged: string[],
  destinations = false
): Promise<ExportStep> {
  const markupWarnings = (assertLibreOfficeMarkupSupport(binary), libreOfficeMarkupWarnings());
  const tagged = options?.tagged ?? true;
  try {
    return { path: await convertWithFilter(docxBuffer, outPdfPath, pdfFilterSpec(tagged, { markup: true, destinations }), options, binary, staged), markupWarnings };
  } catch (markupErr: unknown) {
    const markupMsg = markupErr instanceof Error ? markupErr.message : String(markupErr);
    const diagnostic = path.join(secureMkdtemp('astra-pdf-diag-'), 'diagnostic.pdf');
    let plain: { ok: true } | { ok: false; error: string };
    try {
      await convertWithFilter(docxBuffer, diagnostic, pdfFilterSpec(tagged), options, binary, undefined);
      plain = { ok: true };
    } catch (plainErr: unknown) {
      plain = { ok: false, error: plainErr instanceof Error ? plainErr.message : String(plainErr) };
    } finally {
      try {
        await fsp.rm(path.dirname(diagnostic), { recursive: true, force: true });
      } catch {
        /* best effort: the diagnostic file is never returned */
      }
    }
    throw markupFailureError(markupMsg, plain);
  }
}

/** LibreOffice: tagged render, retried once untagged; both failing is a structured RenderError. */
async function convertWithLibreOfficePlain(
  docxBuffer: Buffer,
  outPdfPath: string,
  options: PdfExportOptions | undefined,
  binary: string,
  staged: string[],
  destinations = false
): Promise<string> {
  const tagged = options?.tagged ?? true;
  if (!tagged) {
    try {
      return await convertWithFilter(docxBuffer, outPdfPath, pdfFilterSpec(false, { destinations }), options, binary, staged);
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : String(err);
      throw new RenderError('', msg, 'untagged');
    }
  }
  try {
    return await convertWithFilter(docxBuffer, outPdfPath, pdfFilterSpec(true, { destinations }), options, binary, staged);
  } catch (taggedErr: unknown) {
    const taggedMsg = taggedErr instanceof Error ? taggedErr.message : String(taggedErr);
    process.stderr.write(`[pdf] tagged render failed (${taggedMsg}); retrying with untagged render\n`);
    try {
      return await convertWithFilter(docxBuffer, outPdfPath, pdfFilterSpec(false, { destinations }), options, binary, staged);
    } catch (untaggedErr: unknown) {
      const untaggedMsg = untaggedErr instanceof Error ? untaggedErr.message : String(untaggedErr);
      throw new RenderError(taggedMsg, untaggedMsg, 'both');
    }
  }
}

/** What one engine returns: the file it wrote, and any best-effort Word view settings that could not be set. */
interface ExportStep {
  path: string;
  markupWarnings?: string[];
}

/** Word (Windows): one export; the tagged flag maps to Word's document-structure-tags switch. */
async function convertWithWord(
  docxBuffer: Buffer,
  outPdfPath: string,
  options: PdfExportOptions | undefined,
  staged: string[],
  hooks: VisualTestHooks,
  markup: boolean
): Promise<ExportStep> {
  const tmpDir = secureMkdtemp('astra-pdf-');
  const tmpDocxPath = path.join(tmpDir, `doc_${Date.now()}.docx`);
  let succeeded = false;
  try {
    await fsp.writeFile(tmpDocxPath, docxBuffer);
    secureFile(tmpDocxPath);
    const generated = path.join(tmpDir, 'word-output.pdf');
    const outcome = await wordDocxToPdf(tmpDocxPath, generated, {
      tagged: options?.tagged ?? true,
      timeoutMs: options?.timeoutMs || 60000,
      ...(markup ? { markup: true, ...(hooks.wordStartState ? { startState: hooks.wordStartState } : {}) } : {}),
      powershellBin: hooks.powershellBin,
      powershellArgs: hooks.powershellArgs,
      ...(hooks.wordRetryPauseMs ? { retryPauseMs: hooks.wordRetryPauseMs } : {}),
    });
    const out = await copyOutPdf(generated, outPdfPath);
    succeeded = true;
    return { path: out, ...(outcome.markup ? { markupWarnings: outcome.markup.warnings } : {}) };
  } finally {
    if (succeeded) {
      try {
        await fsp.rm(tmpDir, { recursive: true, force: true });
      } catch {
        keepForForensics(tmpDir, 'could not remove tmp dir after success');
      }
    } else {
      staged.push(tmpDir);
    }
  }
}

/**
 * Per-filter LibreOffice retry cap. Total LO spawns per convertDocxToPdf call
 * are bounded at 2 filter stages x MAX_CONVERT_ATTEMPTS = 6 processes.
 */
const MAX_CONVERT_ATTEMPTS = 3;

/** Best-effort removal of a staged failure dir after fallback success (one retry; logs when retained). */
async function removeStagedDir(dir: string): Promise<void> {
  for (let attempt = 1; attempt <= 2; attempt++) {
    try {
      await fsp.rm(dir, { recursive: true, force: true });
      return;
    } catch {
      if (attempt < 2) {
        await new Promise((r) => setTimeout(r, 100));
      }
    }
  }
  keepForForensics(dir, 'could not remove staged tmp dir after fallback success');
}

/** Copy a generated PDF to its destination with the hardened write (no symlink follow, 0644). */
async function copyOutPdf(generatedPdfPath: string, outPdfPath: string): Promise<string> {
  const targetDir = path.dirname(path.resolve(outPdfPath));
  // M1: refuse dangling-symlink PDF targets before the copy-out lands
  // (lstat chain + O_NOFOLLOW write closes the check-then-use window).
  assertWriteTargetNoSymlink(path.resolve(outPdfPath));
  await fsp.mkdir(targetDir, { recursive: true });
  assertWriteTargetNoSymlink(path.resolve(outPdfPath));

  await writeFileNoFollow(path.resolve(outPdfPath), await fsp.readFile(generatedPdfPath));
  // Normalize the output mode with the sibling exporters (0644): the
  // hardened write above creates 0600 (LO-temp inheritance) while
  // docx/html/md outputs land 0644. Explicit chmod, not umask-dependent.
  fs.chmodSync(path.resolve(outPdfPath), 0o644);
  return path.resolve(outPdfPath);
}

async function convertWithFilter(
  docxBuffer: Buffer,
  outPdfPath: string,
  filterSpec: string,
  options: PdfExportOptions | undefined,
  binary: string,
  stagedForensics?: string[]
): Promise<string> {
  const tmpDir = secureMkdtemp('astra-pdf-');
  const tmpDocxPath = path.join(tmpDir, `doc_${Date.now()}.docx`);

  let succeeded = false;
  try {
    await fsp.writeFile(tmpDocxPath, docxBuffer);
    secureFile(tmpDocxPath);

    let converted = false;
    let lastError: Error | null = null;
    for (let attempt = 1; attempt <= MAX_CONVERT_ATTEMPTS; attempt++) {
      try {
        await new Promise<void>((resolve, reject) => {
          const child = spawn(
            binary,
            [`-env:UserInstallation=${pathToFileURL(path.join(tmpDir, 'lo_profile')).href}`, '--headless', '--convert-to', filterSpec, tmpDocxPath, '--outdir', tmpDir],
            { stdio: ['ignore', 'pipe', 'pipe'], detached: process.platform !== 'win32' }
          );

          let stderr = '';
          const MAX_STDERR_BYTES = 8 * 1024;
          child.stderr.on('data', (d) => {
            if (stderr.length < MAX_STDERR_BYTES) stderr += d.toString().slice(0, MAX_STDERR_BYTES - stderr.length);
          });

          let settled = false;
          const killTree = () => {
            if (child.pid && process.platform !== 'win32') {
              try { process.kill(-child.pid, 'SIGKILL'); } catch { child.kill('SIGKILL'); }
            } else {
              child.kill('SIGKILL');
            }
          };

          const timeout = setTimeout(() => {
            if (settled) return;
            settled = true;
            killTree();
            reject(new Error(`PDF conversion timed out after ${options?.timeoutMs || 30000}ms`));
          }, options?.timeoutMs || 30000);

          child.on('close', (code) => {
            clearTimeout(timeout);
            if (settled) return;
            settled = true;
            if (code === 0) {
              resolve();
            } else {
              reject(new Error(`LibreOffice exited with code ${code}: ${stderr.trim()}`));
            }
          });

          child.on('error', (err) => {
            clearTimeout(timeout);
            if (settled) return;
            settled = true;
            reject(err);
          });
        });
        converted = true;
        break;
      } catch (err: unknown) {
        lastError = err instanceof Error ? err : new Error(String(err));
        if (attempt < 3) {
          await new Promise((r) => setTimeout(r, 250 * attempt));
        }
      }
    }
    if (!converted && lastError) {
      throw lastError;
    }

    const expectedPdfName = path.basename(tmpDocxPath).replace(/\.docx$/i, '.pdf');
    const generatedPdfPath = path.join(tmpDir, expectedPdfName);

    if (!fs.existsSync(generatedPdfPath)) {
      throw new Error(`PDF conversion failed: output file ${generatedPdfPath} was not created`);
    }

    const written = await copyOutPdf(generatedPdfPath, outPdfPath);
    succeeded = true;
    return written;
  } finally {
    if (succeeded) {
      try {
        await fsp.rm(tmpDir, { recursive: true, force: true });
      } catch {
        keepForForensics(tmpDir, 'could not remove tmp dir after success');
      }
    } else if (stagedForensics) {
      stagedForensics.push(tmpDir);
    } else {
      keepForForensics(tmpDir, 'PDF export failed');
    }
  }
}

/**
 * Converts a DocumentAST into a PDF file on disk.
 * If docxBuffer is supplied, it is converted directly.
 */
export async function convertAstToPdf(
  ast: DocumentAST,
  outPdfPath: string,
  docxBuffer?: Buffer,
  options?: PdfExportOptions
): Promise<string> {
  if (docxBuffer) {
    return convertDocxToPdf(docxBuffer, outPdfPath, options);
  }
  throw new Error('convertAstToPdf requires docxBuffer of the OOXML package to export to PDF');
}
