import { type MarkupReport, type ReferenceReport, type RasterizerReport, type RendererReport, type TocReport } from '@attentionform/astra-engine/internal';
import { describeReferenceReport, markupNotes, parseRasterizerPreference, parseRendererPreference, tocNotes } from '@attentionform/astra-engine/internal';
import { print, printStderr, type GlobalOpts } from './output';

/**
 * The flags that choose how a page or PDF is rendered. Shared by `visual`, `inspect --visual` and `export`,
 * so the three commands read them identically:
 *   --renderer auto|word|libreoffice      (env ASTRA_RENDERER)
 *   --pdf-to-image auto|windows|poppler   (env ASTRA_PDF_TO_IMAGE; page images only)
 *   --allow-network-references | --no-allow-network-references   (env ASTRA_ALLOW_NETWORK_REFERENCES)
 *   --show-markup | --no-show-markup                             (env ASTRA_SHOW_MARKUP)
 * Each value flag takes `--flag value` or `--flag=value`. The last flag of a pair wins.
 */
export interface RenderFlags {
  renderer?: string;
  pdfToImage?: string;
  allowNetworkReferences?: boolean;
  showMarkup?: boolean;
  /** Page images only: pixels per inch (72 to 300). */
  dpi?: number;
  /** Page images only: JPEG quality (1 to 100). */
  jpegQuality?: number;
}

export type RenderFlagResult =
  | { matched: false }
  | { matched: true; next: number }
  | { matched: true; error: string };

/**
 * Try to read one render flag at `args[i]`. Returns `{ matched: false }` for any other argument, so the
 * caller's own parsing continues. On a match, `next` is the index of the last argument consumed.
 */
export function readRenderFlag(
  command: string,
  args: string[],
  i: number,
  flags: RenderFlags,
  opts: { pdfToImage: boolean }
): RenderFlagResult {
  const a = args[i];
  if (a === '--allow-network-references') {
    flags.allowNetworkReferences = true;
    return { matched: true, next: i };
  }
  if (a === '--no-allow-network-references') {
    flags.allowNetworkReferences = false;
    return { matched: true, next: i };
  }
  if (a === '--show-markup') {
    flags.showMarkup = true;
    return { matched: true, next: i };
  }
  if (a === '--no-show-markup') {
    flags.showMarkup = false;
    return { matched: true, next: i };
  }
  if (opts.pdfToImage) {
    for (const [name, key, min, max] of [['dpi', 'dpi', 72, 300], ['jpeg-quality', 'jpegQuality', 1, 100]] as const) {
      const flag = `--${name}`;
      if (a !== flag && !a.startsWith(`${flag}=`)) continue;
      const raw = a === flag ? args[i + 1] : a.slice(flag.length + 1);
      const n = raw === undefined ? NaN : Number(raw);
      if (!Number.isInteger(n) || n < min || n > max) return { matched: true, error: `${command} ${flag} requires an integer from ${min} to ${max}` };
      flags[key] = n;
      return { matched: true, next: a === flag ? i + 1 : i };
    }
  }
  for (const name of opts.pdfToImage ? (['renderer', 'pdf-to-image'] as const) : (['renderer'] as const)) {
    const flag = `--${name}`;
    let value: string | undefined;
    let next = i;
    if (a === flag) {
      value = args[i + 1];
      next = i + 1;
      if (value === undefined) {
        return { matched: true, error: `${command} ${flag} requires a value (${name === 'renderer' ? 'auto|word|libreoffice' : 'auto|windows|poppler'})` };
      }
    } else if (a.startsWith(`${flag}=`)) {
      value = a.slice(flag.length + 1);
    } else {
      continue;
    }
    try {
      if (name === 'renderer') {
        const parsed = parseRendererPreference(value, 'flag');
        if (parsed === undefined) return { matched: true, error: `${command} ${flag} requires a value (auto|word|libreoffice)` };
        flags.renderer = parsed;
      } else {
        const parsed = parseRasterizerPreference(value, 'flag');
        if (parsed === undefined) return { matched: true, error: `${command} ${flag} requires a value (auto|windows|poppler)` };
        flags.pdfToImage = parsed;
      }
    } catch (err: unknown) {
      return { matched: true, error: `${command}: ${err instanceof Error ? err.message.replace(/^E_VALIDATION:\s*/, '') : String(err)}` };
    }
    return { matched: true, next };
  }
  return { matched: false };
}

/** The engine options for the parsed flags (a flag that was not given is left out, so the environment applies). */
export function renderOptionsFromFlags(flags: RenderFlags): {
  renderer?: 'auto' | 'word' | 'libreoffice';
  pdfToImage?: 'auto' | 'windows' | 'poppler';
  allowNetworkReferences?: boolean;
  showMarkup?: boolean;
  dpi?: number;
  jpegQuality?: number;
} {
  return {
    ...(flags.dpi !== undefined ? { dpi: flags.dpi } : {}),
    ...(flags.jpegQuality !== undefined ? { jpegQuality: flags.jpegQuality } : {}),
    ...(flags.renderer !== undefined ? { renderer: flags.renderer as 'auto' | 'word' | 'libreoffice' } : {}),
    ...(flags.pdfToImage !== undefined ? { pdfToImage: flags.pdfToImage as 'auto' | 'windows' | 'poppler' } : {}),
    ...(flags.allowNetworkReferences !== undefined ? { allowNetworkReferences: flags.allowNetworkReferences } : {}),
    ...(flags.showMarkup !== undefined ? { showMarkup: flags.showMarkup } : {}),
  };
}

export interface RenderFacts {
  renderer?: RendererReport;
  rasterizer?: RasterizerReport;
  references?: ReferenceReport;
  markup?: MarkupReport;
  toc?: TocReport;
}

/**
 * `note:` lines on stderr (never stdout, so `--json` output stays pure) for what the caller should know:
 * a fallback to another engine, network references that were not loaded or may be loaded, and (markup only) the
 * contract and privacy sentences with any warnings.
 */
export function printRenderNotes(facts: RenderFacts): string[] {
  const notes: string[] = [];
  const r = facts.renderer;
  if (r?.fallbackFrom) notes.push(`renderer: ${r.fallbackFrom} could not render this document (${r.fallbackReason ?? 'no reason given'}); used ${r.used} instead`);
  const p = facts.rasterizer;
  if (p?.fallbackFrom) notes.push(`pdf-to-image: ${p.fallbackFrom} could not draw the pages (${p.fallbackReason ?? 'no reason given'}); used ${p.used} instead`);
  const ref = facts.references ? describeReferenceReport(facts.references) : null;
  if (ref) notes.push(ref);
  // Every markup render says what the view is and that the output shows author names, deleted text and comments.
  if (facts.markup) notes.push(...markupNotes(facts.markup));
  for (const n of notes) printStderr(`note: ${n}`);
  // Page numbers that could not be verified are a warning: the output is written, but its table of contents may be wrong.
  const toc = tocNotes(facts.toc);
  if (facts.toc?.status === 'unverified') for (const line of toc) printStderr(line.startsWith('  ') ? line : `warning: ${line}`);
  else for (const line of toc) printStderr(`note: ${line}`);
  return [...notes, ...toc];
}

/** The `toc:` line of a plain result: the status of the table of contents (nothing when the document has none). */
export function printTocLine(out: GlobalOpts, toc: TocReport | undefined): void {
  if (toc && toc.status !== 'none') print(out, `toc: ${toc.status}${toc.reason ? ` (${toc.reason})` : ''}`);
}

/** Plain name of the engine that rendered, for messages that used to say "LibreOffice". */
export function rendererLabel(r: RendererReport | undefined): string {
  return r?.used === 'word' ? 'Word' : 'LibreOffice';
}
