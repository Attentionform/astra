/**
 * The horizontal alignment of each column of a Markdown table.
 *
 * A mark in the separator row wins: `:---:` centres, `---:` right-aligns, `:---` and `---` leave the column on the left. A column with no
 * mark is right-aligned only when its filled cells are all formatted amounts, so a column of costs lines up and a column of years, order
 * numbers or ZIP codes stays as written. Use `---:` to align those.
 */

export type ColumnAlign = 'left' | 'center' | 'right';

/** Currency signs and codes that mark a number as an amount, longest first. */
const CURRENCY = String.raw`(?:US\$|R\$|A\$|C\$|[$€£¥₹₩₽₺]|USD|EUR|GBP|JPY|CHF|CAD|AUD|CNY|INR|SEK|NOK|DKK|PLN|CZK|kr|zł|Kč)`;
/** A number with thousands separators (`1,200`, `1.234.567,89`, `12 000`) or decimals (`3.14`). */
const FORMATTED = String.raw`\d{1,3}(?:[,. \u00a0\u202f]\d{3})+(?:[.,]\d+)?|\d+[.,]\d+`;
/** Any number: the formatted forms, or digits only. */
const ANY_NUMBER = String.raw`(?:${FORMATTED}|\d+)`;
const MAGNITUDE = '(?:[kKmMbB]|bn|mm)?';

const FORMATTED_ONLY = new RegExp(`^(?:${FORMATTED})$`);
const MARKED_NUMBER = new RegExp(`^${ANY_NUMBER}${MAGNITUDE}$`);
const CURRENCY_FIRST = new RegExp(`^${CURRENCY}\\s?`);
const CURRENCY_LAST = new RegExp(`\\s?${CURRENCY}$`);

/** A cell that says nothing: empty, or only a dash. It does not stop a column of amounts from lining up. */
function isNeutral(text: string): boolean {
  return /^[-–—−]?$/.test(text.trim());
}

/** Whether a cell reads as a formatted amount: currency, a percentage, a number with thousands separators or decimals. */
export function isFormattedAmount(cell: string): boolean {
  let text = cell.replace(/[*_`~]/g, '').trim();
  // Accounting negatives: (1,200).
  text = text.replace(/^\(\s*(.*?)\s*\)$/, '$1');
  const sign = /^[+\-−±]\s?/;
  text = text.replace(sign, '');
  let marked = false;
  if (CURRENCY_FIRST.test(text)) {
    text = text.replace(CURRENCY_FIRST, '');
    marked = true;
    text = text.replace(sign, '');
  } else if (CURRENCY_LAST.test(text)) {
    text = text.replace(CURRENCY_LAST, '');
    marked = true;
  }
  if (/\s?%$/.test(text)) {
    text = text.replace(/\s?%$/, '');
    marked = true;
  }
  return marked ? MARKED_NUMBER.test(text) : FORMATTED_ONLY.test(text);
}

/**
 * The alignment to set on each column, or null where the column keeps the table's default (left).
 * `marks` are the separator-row marks: 'left', 'center', 'right' or null for no mark.
 */
export function columnAlignments(marks: ReadonlyArray<string | null | undefined>, rows: readonly (readonly string[])[]): Array<ColumnAlign | null> {
  return marks.map((mark, column) => {
    if (mark === 'center' || mark === 'right') return mark;
    if (mark === 'left') return null;
    const cells = rows.map((row) => row[column] ?? '').filter((cell) => !isNeutral(cell));
    return cells.length > 0 && cells.every(isFormattedAmount) ? 'right' : null;
  });
}
