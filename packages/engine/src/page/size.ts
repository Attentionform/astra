/**
 * A width or an indent that follows the page: `"text"`, `"page"`, a share of the text width such as `"50%"`, or a length such as
 * `"120mm"`. A recipe written with these fits any paper and margins.
 */
import { toError } from '../errors';
import { textWidthTwipsOf, usableAreaOf } from '../operations/chart-size';
import { parseLength } from './length';

type PageSetup = Parameters<typeof textWidthTwipsOf>[0];

/** The section's paper width and side margins in twips. A gutter on the left is part of the left margin. */
export function sidesOf(pageSetup: PageSetup): { paper: number; left: number; right: number } {
  const whole = usableAreaOf({ ...(pageSetup ?? {}), marginLeft: 0, marginRight: 0, gutter: 0 });
  const left = (pageSetup?.marginLeft ?? 1440) + (pageSetup?.gutterAtTop ? 0 : (pageSetup?.gutter ?? 0));
  return { paper: Math.round(whole.widthEmu / 635), left, right: pageSetup?.marginRight ?? 1440 };
}

/** A width in twips. A number is returned as it is: each operation keeps its own unit for numbers. */
export function widthOnPage(value: number | string, pageSetup: PageSetup, what: string): number {
  if (typeof value === 'number') return value;
  // The text area that content stands in: one column, in a section with several.
  if (value === 'text' || value === 'column') return textWidthTwipsOf(pageSetup);
  if (value === 'page') return sidesOf(pageSetup).paper;
  const percent = percentOf(value, what);
  if (percent !== undefined) return Math.round((textWidthTwipsOf(pageSetup) * percent) / 100);
  if (!/[a-z"]/i.test(value)) {
    throw toError('E_VALIDATION', `${what} '${value}' is not a width`, 'give "text", "column", "page", a share of the text width such as "50%", or a length such as "120mm".');
  }
  return parseLength(value, what);
}

/** The number of a percentage from 1 to 100, or undefined when the text is not a percentage. */
export function percentOf(value: unknown, what: string): number | undefined {
  const m = typeof value === 'string' ? /^\s*(\d+(?:\.\d+)?)\s*%\s*$/.exec(value) : null;
  if (!m) return undefined;
  const percent = Number(m[1]);
  if (percent <= 0 || percent > 100) throw toError('E_VALIDATION', `${what} '${value}' is outside 1% to 100%`, 'give a share from "1%" to "100%", or "page" for the paper width.');
  return percent;
}
