/**
 * Document census counters (words / paragraphs / tables / images + page estimate).
 *
 * Single source of truth for the CLI `stats` command and the MCP
 * `get_stats` tool: both import these counters, so the two surfaces can
 * never disagree on what a word or a paragraph is. Relocated from
 * `packages/cli/src/cli/io.ts` (which now re-exports them) and extended
 * with table / image tallies for the agent census.
 */
import { characterInTree } from './ooxml/paragraph-text';

/** Nearest enclosing ancestor with the given tag name, or null. For a given
 *  tag each node has exactly one nearest owner, which is what makes per-owner
 *  counting dedupe (nested text never repeats per ancestor). */
function nearestOwner(el: unknown, tagName: string): unknown {
  let cur = (el as { parentNode?: unknown }).parentNode;
  while (cur && typeof cur === 'object') {
    const e = cur as { tagName?: string; parentNode?: unknown };
    if (e.tagName === tagName) return e;
    cur = e.parentNode;
  }
  return null;
}

/** Stats recipe: body paragraph text plus table cell text (cells joined with spaces).
 *  Headers, footers, footnotes, comments, and field-code instructions are excluded.
 *  Nested tables: every w:t is counted once — a cell's own text is kept separate
 *  from the cells of a table nested inside it, so nested text never repeats per
 *  ancestor. Textbox content (w:txbxContent) counts as its own paragraph run:
 *  a w:t is swept by exactly one nearest w:p owner, so a textbox paragraph's
 *  text is never also grabbed by the host paragraph around it. Paragraphs
 *  counts paragraph nodes only. Pages is a rough 500-words-per-page estimate. */
export function tableCellTextSpaced(node: { metadata?: { text?: string }; xml?: unknown }): string | undefined {
  try {
    const xml = (node as { xml?: { getElementsByTagName?: (n: string) => { length: number; [i: number]: unknown } } }).xml;
    if (!xml || typeof xml.getElementsByTagName !== 'function') return undefined;
    const tcs = xml.getElementsByTagName('w:tc') as unknown as { length: number; [i: number]: Element };
    if (!tcs || tcs.length === 0) return undefined;
    const cells: string[] = [];
    for (let i = 0; i < tcs.length; i++) {
      const tc = tcs[i] as Element;
      const paras = tc.getElementsByTagName('w:p');
      if (paras.length > 0) {
        const parts: string[] = [];
        for (let p = 0; p < paras.length; p++) {
          const para = paras[p] as Element;
          // Nested-table paragraphs belong to a closer w:tc and are counted by
          // that cell's own iteration — skip them here.
          if (nearestOwner(para, 'w:tc') !== tc) continue;
          const runs = para.getElementsByTagName('*');
          let t = '';
          for (let r = 0; r < runs.length; r++) {
            const run = runs[r] as Element;
            // A run below a textbox-nested table has a deeper w:tc owner; that
            // cell's own iteration counts it, so keep it out of this text.
            if (nearestOwner(run, 'w:tc') !== tc) continue;
            // Textbox paragraphs own their runs: the host paragraph's sweep
            // skips them here so the textbox w:p's own iteration counts each
            // w:t exactly once instead of twice.
            if (nearestOwner(run, 'w:p') !== para) continue;
            t += characterInTree(run);
          }
          if (t.trim().length > 0) parts.push(t.trim());
        }
        if (parts.length > 0) cells.push(parts.join(' '));
      } else {
        const runs = tc.getElementsByTagName('*');
        let t = '';
        for (let r = 0; r < runs.length; r++) {
          const run = runs[r] as Element;
          if (nearestOwner(run, 'w:tc') !== tc) continue;
          t += characterInTree(run);
        }
        if (t.trim().length > 0) cells.push(t.trim());
      }
    }
    if (cells.length === 0) return '';
    return cells.join(' ');
  } catch {
    return undefined;
  }
}

/** Count of nested w:tbl descendants inside a table node's own XML. xmldom's
 *  getElementsByTagName returns descendants only (the node's own w:tbl is
 *  excluded), so a count of 0 means a flat table — flat-document tallies are
 *  unchanged. Non-inspectable XML degrades to 0 instead of throwing. */
function nestedTableCount(node: { xml?: unknown }): number {
  try {
    const xml = (node as { xml?: { getElementsByTagName?: (n: string) => { length: number } } }).xml;
    if (!xml || typeof xml.getElementsByTagName !== 'function') return 0;
    return xml.getElementsByTagName('w:tbl').length;
  } catch {
    return 0;
  }
}

/**
 * A one-cell table with a fill is the callout (note box) shape, not a data table. The file carries no marker, so
 * the shape is the signal: the callout op and the Markdown alert write exactly this, and a shaded one-cell table
 * reads as a callout to the eye as well. `dims` is the grid size when the caller already has it (merged cells
 * counted); without it the rows and cells are counted in the table's own XML.
 */
export function isCalloutTable(node: { xml?: unknown }, dims?: { rows: number; cols: number } | null): boolean {
  try {
    const xml = (node as { xml?: Element }).xml;
    if (!xml || typeof xml.getElementsByTagName !== 'function') return false;
    if (dims) {
      if (dims.rows !== 1 || dims.cols !== 1) return false;
    } else {
      const rows = Array.from(xml.childNodes).filter((n) => (n as Element).nodeType === 1 && (n as Element).tagName === 'w:tr') as Element[];
      if (rows.length !== 1) return false;
      const cells = Array.from(rows[0].childNodes).filter((n) => (n as Element).nodeType === 1 && (n as Element).tagName === 'w:tc');
      if (cells.length !== 1) return false;
    }
    const fill = xml.getElementsByTagName('w:shd')[0]?.getAttribute('w:fill') ?? '';
    return /^[0-9A-Fa-f]{6}$/.test(fill);
  } catch {
    return false;
  }
}

/** Count of explicit page breaks on a node (type 'pageBreak', text '[Page Break]', or <w:br w:type="page"/>). */
export function countExplicitPageBreaks(node: { type?: string; metadata?: { text?: string }; xml?: unknown }): number {
  if (node.type === 'pageBreak') return 1;
  const text = node.metadata?.text || '';
  let count = text === '[Page Break]' ? 1 : 0;
  try {
    const xml = node.xml as Element | undefined;
    if (xml && typeof xml.getElementsByTagName === 'function') {
      const brs = xml.getElementsByTagName('w:br');
      let brCount = 0;
      for (let i = 0; i < brs.length; i++) {
        if ((brs[i] as Element).getAttribute('w:type') === 'page') brCount++;
      }
      if (brCount > count) count = brCount;
    }
  } catch {
    // degraded xml: fall back
  }
  return count;
}

/**
 * The four terms of the page estimate, each in pages, before rounding up: words, tables and callouts, images and page breaks. Only the words are measured. A table or callout counts 0.45 page, an image 0.5 and a page break 1.
 */
export interface PageTerms {
  words: number;
  tables: number;
  images: number;
  pageBreaks: number;
}

/**
 * The counts that `computeDocStats` returns: words, paragraphs, tables, callouts and images, and an estimated page count.
 */
export interface DocStats {
  words: number;
  paragraphs: number;
  /** A rough estimate: `max(1, ceil(sum of pageTerms))`. Not the renderer's page count. */
  pages: number;
  /** The terms of the page estimate, in pages. `pageTerms.tables` covers the tables and the callouts together. */
  pageTerms: PageTerms;
  /** Data tables. A callout (one filled cell) is counted in `callouts`, not here. */
  tables: number;
  /** Callouts: one-cell filled tables, such as a `> [!NOTE]` alert or a callout op. */
  callouts: number;
  images: number;
}

/**
 * Counts the words, paragraphs, tables, callouts and images of a document, and estimates its pages. It reads the AST, so it is fast.
 * `tables` counts the table nodes that are not callouts, and the tables nested in their cells. A table that sits inside a text box or a shape has no node of its own and is not counted,
 * so `tables` can be lower than a count of `w:tbl` elements in the file. `callouts` counts the one-cell tables with a fill.
 * `pages` is an estimate, `max(1, ceil(words / 450 + (tables + callouts) * 0.45 + images * 0.5 + pageBreaks))`, and `pageTerms` holds the four terms of that sum.
 */
export function computeDocStats(ast: { sections: Array<{ nodes: Array<{ type: string; metadata: { text?: string; hasImage?: boolean }; xml?: unknown }> }> }): DocStats {
  let words = 0;
  let paragraphs = 0;
  let tables = 0;
  let callouts = 0;
  let images = 0;
  let pageBreaks = 0;
  for (const sec of ast.sections) {
    for (const node of sec.nodes) {
      if (node.type === 'paragraph') paragraphs += 1;
      if (node.type === 'table') {
        if (isCalloutTable(node)) callouts += 1;
        else tables += 1;
        tables += nestedTableCount(node);
      }
      if (node.type === 'image') images += 1;
      pageBreaks += countExplicitPageBreaks(node);
      let text = node.metadata?.text ?? '';
      // Table nodes carry concatenated cell text in metadata.text (no cell
      // boundaries), which fuses edge words. Re-space via w:tc/w:p so the
      // count matches the documented recipe and the markdown export.
      if (node.type === 'table') {
        const spaced = tableCellTextSpaced(node);
        if (spaced !== undefined) text = spaced;
      }
      const hits = text.match(/\S+/g);
      if (hits) words += hits.length;
    }
  }
  // Layout-weighted editorial page budget:
  // - Prose: standard dense estimate ~450 words/page.
  // - Tables and callouts: +0.45 page budget each.
  // - Images: +0.50 page budget per embedded image figure.
  // - Page breaks: +1 page budget per explicit page break.
  const pageTerms: PageTerms = {
    words: words / 450,
    tables: (tables + callouts) * 0.45,
    images: images * 0.50,
    pageBreaks,
  };
  const pageBudget = pageTerms.words + pageTerms.tables + pageTerms.images + pageTerms.pageBreaks;
  return { words, paragraphs, pages: Math.max(1, Math.ceil(pageBudget)), pageTerms, tables, callouts, images };
}

/** `pageTerms` rounded to two decimals, for output that people and agents read (the exact terms stay in `computeDocStats`). */
export function roundedPageTerms(terms: PageTerms): PageTerms {
  const r = (n: number): number => Math.round(n * 100) / 100;
  return { words: r(terms.words), tables: r(terms.tables), images: r(terms.images), pageBreaks: r(terms.pageBreaks) };
}

/** The recipe of the page estimate, as printed by the CLI. */
export const PAGE_ESTIMATE_RECIPE = 'pages~ = max(1, ceil(words/450 + 0.45 per table or callout + 0.5 per image + 1 per page break))';

/**
 * The sentence that says how much of the estimate is not counted from words, or '' when none of it is. It gives
 * no accuracy figure: the estimate cannot see spacing, page size, columns, anchored images or table size.
 */
export function describePageEstimate(stats: Pick<DocStats, 'pages' | 'pageTerms'>): string {
  const t = stats.pageTerms;
  const other = t.tables + t.images + t.pageBreaks;
  if (other <= 0) return '';
  const rounded = Math.round(other * 100) / 100;
  return `of which ~${rounded} pages are counted from tables, callouts, images and page breaks, which the estimate cannot size; "astra visual" gives the renderer's count`;
}
