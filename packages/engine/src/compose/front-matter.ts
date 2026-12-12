/**
 * The front matter of a Markdown file: `name: value` lines between two `---` lines at the very top. It names what goes into the placeholders
 * of a document (and, in a Markdown template, what the template is built on).
 *
 * Only a block that is `name: value` lines all through is front matter. Anything else that starts with `---` stays Markdown, a divider and
 * what follows it, as before.
 */
export interface FrontMatter {
  /** The values by name, the names in lower case, in the order they were written. */
  values: Map<string, string>;
  /** The Markdown without the front matter. Its lines keep their numbers: the front matter is left as empty lines. */
  body: string;
}

const ENTRY = /^([\p{L}][\p{L}\p{N} ._@-]*?)[ \t]*:(?:[ \t]+(.*))?$/u;

export function readFrontMatter(markdown: string): FrontMatter | null {
  const lines = markdown.replace(/^\uFEFF/, '').split(/\r?\n/);
  if (lines[0]?.trimEnd() !== '---') return null;
  const end = lines.findIndex((line, i) => i > 0 && (line.trimEnd() === '---' || line.trimEnd() === '...'));
  if (end < 0) return null;
  const values = new Map<string, string>();
  for (const line of lines.slice(1, end)) {
    if (line.trim() === '' || line.startsWith('#')) continue;
    const entry = ENTRY.exec(line.trimEnd());
    if (!entry) return null;
    values.set(entry[1].trim().toLowerCase(), unquote((entry[2] ?? '').trim()));
  }
  if (values.size === 0) return null;
  return { values, body: [...lines.slice(0, end + 1).map(() => ''), ...lines.slice(end + 1)].join('\n') };
}

function unquote(value: string): string {
  const quote = value[0];
  if (value.length < 2 || (quote !== '"' && quote !== "'") || !value.endsWith(quote)) return value;
  const inner = value.slice(1, -1);
  return quote === '"' ? inner.replace(/\\(["\\])/g, '$1') : inner.replace(/''/g, "'");
}
