/**
 * A Markdown template: a `.md` file whose front matter names what it is built on and its variables with their defaults, and whose body uses
 * them as `{{name}}`.
 *
 * ```markdown
 * ---
 * template: report
 * style-guide: corporate
 * title: Quarterly review {{quarter}}
 * quarter: Q1
 * client:
 * ---
 * ## Summary
 *
 * Sales for {{client}} in {{quarter}}.
 * ```
 *
 * Every `{{name}}` outside code and formulas is a variable. A variable with no value becomes a placeholder `[name]`, which `fill` fills later.
 */
import { Marked } from 'marked';
import { readFrontMatter } from './front-matter';
import { lexMarkdown } from './math-extensions';

/** The front matter names that say what the template is built on; every other name is a variable. */
const BASE_KEYS = new Set(['template', 'style-guide']);
const VARIABLE = /\{\{[ \t]*([\p{L}\p{N}][\p{L}\p{N}_.-]*)[ \t]*\}\}/gu;
/** Tokens whose text is not Markdown: a variable in one is left as written. The braces of a formula are LaTeX. */
const LITERAL_TOKENS = new Set(['code', 'codespan', 'blockMath', 'parenMath', 'dollarMath']);
/** What may stand before a value on its line when the value is the first thing of a block: indent, quote marks and list markers. */
const BLOCK_START = /^[ \t]*(?:(?:>|[-*+]|\d{1,9}[.)])[ \t]*)*$/;

export interface MarkdownTemplate {
  /** The built-in template or Word file that the document is made from; undefined for a blank one. */
  template?: string;
  /** The style guide, a name or a path. */
  styleGuide?: string;
  /** The Markdown to compose: front matter with the variables and their values, then the body with the variables replaced. */
  markdown: string;
  /** The variables that have no value, by name. Each is written as `[name]`. */
  unfilled: string[];
  /** The variables that the body or the front matter uses. A front matter name among them is not reported as unused. */
  used: string[];
}

export function readMarkdownTemplate(source: string, given: Readonly<Record<string, string>> = {}, options: { dollarMath?: boolean } = {}): MarkdownTemplate {
  const front = readFrontMatter(source);
  const declared = front?.values ?? new Map<string, string>();
  const body = front ? front.body : source;

  const values = new Map<string, string>();
  for (const [name, value] of declared) if (!BASE_KEYS.has(name)) values.set(name, value);
  const provided = new Map(Object.entries(given).map(([name, value]) => [name.trim().toLowerCase(), String(value)]));
  for (const [name, value] of provided) values.set(name, value);

  const used = new Set<string>();
  const unfilled = new Set<string>();
  const resolve = (written: string, escape: (value: string, atLineStart: boolean) => string, atLineStart: boolean): string => {
    const name = written.toLowerCase();
    used.add(name);
    const value = values.get(name);
    if (value !== undefined && value !== '') return escape(value.replace(/\s*\r?\n\s*/g, ' '), atLineStart);
    unfilled.add(written);
    return escape(`[${written}]`, atLineStart);
  };

  // A value in the front matter can use another variable (`title: Review {{quarter}}`); it is plain text there, not Markdown.
  const fields = new Map<string, string>();
  for (const [name, value] of values) {
    if (value === '') continue;
    fields.set(name, value.replace(VARIABLE, (_, other: string) => resolve(other, (plain) => plain, false)));
  }

  // Each variable is first swapped for a plain word, and the Markdown is read as the composer reads it, to see which of them sit in code.
  const written: string[] = [];
  const marked = body.replace(VARIABLE, (_, name: string) => `astraVar${written.push(name) - 1}q`);
  const literal = new Set<number>();
  new Marked().walkTokens(lexMarkdown(marked, options), (token) => {
    if (!LITERAL_TOKENS.has(token.type)) return;
    for (const found of token.raw.matchAll(/astraVar(\d+)q/g)) literal.add(Number(found[1]));
  });
  const originals = [...body.matchAll(VARIABLE)].map((match) => match[0]);
  const replaced = marked.replace(/astraVar(\d+)q/g, (_, index: string, at: number) => {
    const i = Number(index);
    if (literal.has(i)) return originals[i];
    const before = marked.slice(0, at);
    return resolve(written[i], escapeMarkdown, BLOCK_START.test(before.slice(before.lastIndexOf('\n') + 1)));
  });

  const head = fields.size > 0 ? `---\n${[...fields].map(([name, value]) => `${name}: ${quote(value)}`).join('\n')}\n---\n` : '';
  const template = declared.get('template');
  const styleGuide = declared.get('style-guide');
  return {
    ...(template ? { template } : {}),
    ...(styleGuide ? { styleGuide } : {}),
    markdown: head + replaced,
    unfilled: [...unfilled],
    used: [...used],
  };
}

/** A value is text: nothing in it is read as Markdown. */
function escapeMarkdown(value: string, atLineStart: boolean): string {
  const escaped = (atLineStart ? value.trimStart() : value).replace(/[\\`*_[\]<>|~$#]/g, '\\$&').replace(/&(?=#?\w+;)/g, '&amp;');
  return atLineStart ? escaped.replace(/^([#+=-])/, '\\$1').replace(/^(\d+)([.)])/, '$1\\$2') : escaped;
}

function quote(value: string): string {
  return `"${value.replace(/(["\\])/g, '\\$1')}"`;
}
