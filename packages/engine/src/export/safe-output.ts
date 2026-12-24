/** What a document holds is data: an exported page or Markdown file must not run it. */

const SCHEMES = new Set(['http', 'https', 'mailto', 'tel', 'sms', 'ftp', 'ftps']);

/** The link as it may be written, or null for one that a browser would run or that opens a file of the reader's computer. */
export function safeHref(href: string): string | null {
  // A browser drops tabs and line ends from an address before it reads the scheme, and other code trims spaces of any kind.
  // eslint-disable-next-line no-control-regex -- control and space characters are what is taken out
  const scheme = /^([a-z][a-z0-9+.-]*):/i.exec(href.replace(/[\s\u0000-\u0020\u007f-\u009f\u200b-\u200f\u2028\u2029\u2060\ufeff]/g, ''))?.[1];
  return scheme === undefined || SCHEMES.has(scheme.toLowerCase()) ? href : null;
}

/** `#rrggbb` (or `#rgb`) from a colour value of the document; undefined for anything else, `auto` included. */
export function safeColor(value: string | null | undefined): string | undefined {
  const hex = /^#?([0-9a-f]{6}|[0-9a-f]{3})$/i.exec(value ?? '')?.[1];
  return hex === undefined ? undefined : `#${hex}`;
}

/** Text of the document in Markdown: a `<` that would open a tag or a comment is written so that it stays a character. */
export const escapeTags = (text: string): string => text.replace(/<(?=[A-Za-z/!?])/g, '&lt;');

/** The tags the Markdown export writes itself. */
const OWN_TAG = /^<\/?(?:u|s|sub|sup|br)\s*\/?>$/;

/**
 * The finished Markdown, with no tag that the export did not write. Text reaches it from many places (headers, captions, chart and picture
 * names, formulas), so the whole is looked at once. Code keeps its text; in a formula a space keeps a `<` from opening a tag.
 */
export function escapeDocumentTags(markdown: string): string {
  // Code keeps its text. A code span the export writes is on one line: two stray backticks further apart open nothing.
  // A link's address in angle brackets is kept only when it begins like an address, which no tag does.
  const kept = /(^(`{3,}|~{3,})[\s\S]*?^\2)|((?<=(?<!\\)(?:\\\\)*)`+)[^\n]*?(?<!`)\3(?!`)|\]\(<(?:[a-z][a-z0-9+.-]+:|#|\.{0,2}\/)[^<>\n]*>\)|(\$\$[\s\S]*?\$\$|(?<!\\)\$[^$\n]*\$)/gm;
  const outside = (text: string) => text.replace(/<[^<>\n]{0,40}>|<(?=[A-Za-z/!?])/g, (found) => (OWN_TAG.test(found) ? found : found.replace(/<(?=[A-Za-z/!?])/, '&lt;')));
  let out = '';
  let at = 0;
  for (const match of markdown.matchAll(kept)) {
    // In a table row a bar ends the cell, and a code span with it.
    if (match[3] !== undefined && /^[>\s]*\|/.test(markdown.slice(markdown.lastIndexOf('\n', match.index) + 1)) && /(?<!\\)(?:\\\\)*\|/.test(match[0])) continue;
    out += outside(markdown.slice(at, match.index)) + (match[4] !== undefined ? match[0].replace(/<(?=[A-Za-z/!?])/g, '< ') : match[0]);
    at = match.index + match[0].length;
  }
  return out + outside(markdown.slice(at));
}
