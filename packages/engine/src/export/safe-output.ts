/** What a document holds is data: an exported page or Markdown file must not run it. */

const SCHEMES = new Set(['http', 'https', 'mailto', 'tel']);

/** The link as it may be written, or null for one that a browser would run or that opens a file of the reader's computer. */
export function safeHref(href: string): string | null {
  // A browser drops tabs and line ends from an address before it reads the scheme.
  // eslint-disable-next-line no-control-regex -- control characters are what is taken out
  const scheme = /^([a-z][a-z0-9+.-]*):/i.exec(href.replace(/[\u0000-\u0020\u007f-\u009f]/g, ''))?.[1];
  return scheme === undefined || SCHEMES.has(scheme.toLowerCase()) ? href : null;
}

/** `#rrggbb` (or `#rgb`) from a colour value of the document; undefined for anything else, `auto` included. */
export function safeColor(value: string | null | undefined): string | undefined {
  const hex = /^#?([0-9a-f]{6}|[0-9a-f]{3})$/i.exec(value ?? '')?.[1];
  return hex === undefined ? undefined : `#${hex}`;
}

/** Text of the document in Markdown: a `<` that would open a tag or a comment is written so that it stays a character. */
export const escapeTags = (text: string): string => text.replace(/<(?=[A-Za-z/!?])/g, '&lt;');
