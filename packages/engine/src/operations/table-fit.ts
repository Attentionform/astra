/**
 * Column widths for a new table that follow the content.
 *
 * A table made with equal columns breaks words in a narrow section: in a two-column newsletter a four-column table gave "Depart/ment" and
 * "$1,240,0/00". The columns now get the width their words need. The header row has priority, so a header word is never cut. The widths
 * are an estimate of Calibri-like text (ASTra does not lay out text), kept a little generous.
 */

/** The text size taken when the caller gives none, in half points (10.5 pt). */
const USUAL_SIZE = 21;
/** Table text is never made smaller than 8 pt, in half points. */
export const SMALLEST_TABLE_SIZE = 16;
/** Slack added to every column so a word that the estimate rates exactly full does not break. */
const SLACK_TWIPS = 20;

/** The width of one character, in ems, for proportional sans text. */
function emOf(ch: string): number {
  if (/[ilI.,:;'|!]/.test(ch)) return 0.27;
  if (/[ftjr()[\]{}\-/\\]/.test(ch)) return 0.36;
  if (/[mwMW@%]/.test(ch)) return 0.8;
  if (/[A-Z]/.test(ch)) return 0.6;
  if (/[0-9$€£¥#]/.test(ch)) return 0.51;
  if (ch === ' ') return 0.23;
  if (/[⺀-鿿가-힯]/.test(ch)) return 1;
  return 0.5;
}

/** The estimated width of a string of text, in twips; bold text is a little wider. `size` is in half points. */
export function estimateTextWidth(text: string, bold = false, size = USUAL_SIZE): number {
  let em = 0;
  for (const ch of text) em += emOf(ch);
  return Math.ceil(em * (bold ? 1.06 : 1) * size * 10);
}

/** The text that shows of a cell of Markdown: marks of emphasis and code dropped, a link as its text. */
function visibleCellText(cell: string): string {
  return cell.replace(/\[([^\]]*)\]\([^)]*\)/g, '$1').replace(/[*_`~]/g, '');
}

/** Where a line can break: at spaces, after a hyphen or slash, and on either side of a Chinese, Japanese or Korean character. */
const BREAKS = /\s+|(?<=[-/])|(?<=[⺀-鿿가-힯])|(?=[⺀-鿿가-힯])/;

/** The widest run of text that cannot break. */
function longestUnbreakable(text: string, bold: boolean, size: number): number {
  let widest = 0;
  for (const word of visibleCellText(text).split(BREAKS)) widest = Math.max(widest, estimateTextWidth(word, bold, size));
  return widest;
}

/**
 * The widths of the columns, in twips, adding up to `available`, or null when equal columns already hold every header word (then the
 * table keeps equal columns). `padding` is the left and right cell margin together.
 */
export function fitColumnWidths(header: readonly string[] | undefined, rows: readonly (readonly string[])[], available: number, padding: number, size = USUAL_SIZE): number[] | null {
  const columns = header?.length ?? rows[0]?.length ?? 0;
  if (columns === 0) return null;
  const equal = available / columns;
  const need = (cells: readonly string[] | undefined, bold: boolean, c: number): number => (cells ? longestUnbreakable(cells[c] ?? '', bold, size) : 0);
  // What each column needs so that no word of its header is cut, and so that no word of its body is cut.
  const headerNeed: number[] = [];
  const bodyNeed: number[] = [];
  const wanted: number[] = [];
  for (let c = 0; c < columns; c++) {
    headerNeed.push(need(header, true, c) + padding + SLACK_TWIPS);
    bodyNeed.push(Math.max(0, ...rows.map((row) => longestUnbreakable(row[c] ?? '', false, size))) + padding + SLACK_TWIPS);
    const whole = Math.max(estimateTextWidth(visibleCellText(header?.[c] ?? ''), true, size), ...rows.map((row) => estimateTextWidth(visibleCellText(row[c] ?? ''), false, size)));
    wanted.push(whole + padding + SLACK_TWIPS);
  }
  if (headerNeed.every((h, c) => h <= equal && bodyNeed[c] <= equal)) return null;
  const sum = (xs: readonly number[]): number => xs.reduce((a, b) => a + b, 0);

  // Step 1: the header words. When even those do not fit, they share the width in proportion to their need.
  let widths = headerNeed.slice();
  if (sum(widths) >= available) return settle(widths.map((w) => (w * available) / sum(widths)), available);
  // Step 2: the body words, as far as the width allows, in proportion to what each column still lacks.
  const lack = bodyNeed.map((b, c) => Math.max(0, b - widths[c]));
  const room = available - sum(widths);
  const lackTotal = sum(lack);
  widths = widths.map((w, c) => w + (lackTotal === 0 ? 0 : lack[c] * Math.min(1, room / lackTotal)));
  // Step 3: what is left goes to the columns that hold long text, in proportion to the text they would like.
  const left = available - sum(widths);
  if (left > 0) {
    const more = wanted.map((w, c) => Math.max(0, w - widths[c]));
    const moreTotal = sum(more);
    widths = widths.map((w, c) => w + (moreTotal === 0 ? left / columns : (left * more[c]) / Math.max(moreTotal, left)));
    const rest = available - sum(widths);
    if (rest > 0) widths = widths.map((w) => w + rest / columns);
  }
  return settle(widths, available);
}

export interface TableFit {
  /** The widths of the columns, or null to keep them equal. */
  widths: number[] | null;
  /** The smaller text size, in half points, that the table needs so that no word breaks. Absent when its usual size does. */
  size?: number;
  /** A word still breaks, at the smallest size. */
  broken: boolean;
}

/**
 * The columns of a new table whose text has the size `size` (half points). When the longest words of the columns do not fit side by side, the
 * text is made smaller, only as far as needed and never below 8 pt.
 */
export function fitTable(header: readonly string[] | undefined, rows: readonly (readonly string[])[], available: number, padding: number, size: number): TableFit {
  const columns = header?.length ?? rows[0]?.length ?? 0;
  const needed = (at: number): number => {
    let total = 0;
    for (let c = 0; c < columns; c++) {
      total += padding + SLACK_TWIPS + Math.max(header ? longestUnbreakable(header[c] ?? '', true, at) : 0, ...rows.map((row) => longestUnbreakable(row[c] ?? '', false, at)));
    }
    return total;
  };
  let at = size;
  while (at > SMALLEST_TABLE_SIZE && needed(at) > available) at--;
  return { widths: fitColumnWidths(header, rows, available, padding, at), ...(at < size ? { size: at } : {}), broken: needed(at) > available };
}

/** Whole twips that add up to the total. */
function settle(widths: readonly number[], total: number): number[] {
  const whole = widths.map((w) => Math.max(1, Math.floor(w)));
  let diff = total - whole.reduce((a, b) => a + b, 0);
  for (let i = 0; diff !== 0; i = (i + 1) % whole.length) {
    whole[i] += diff > 0 ? 1 : -1;
    diff += diff > 0 ? -1 : 1;
  }
  return whole;
}
