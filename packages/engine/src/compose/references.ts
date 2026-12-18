// Labels and cross-references in Markdown: `{#eq:name}`, `{#fig:name}`, `{#tab:name}` and `{#sec:name}` label something, and `@eq:name`
// cites it. A reference becomes one private-use character before parsing, so that it travels through the text untouched; the field replaces
// that character once everything it can cite exists.
import type { Operation } from '../operation-schema';
import type { ReferenceKind } from '../operations/numbering';
import { toError } from '../errors';

const NAME = '[A-Za-z0-9_](?:[A-Za-z0-9_:-]{0,28}[A-Za-z0-9_])?';
/** A reference is not part of a word, an address or a path: `me@sec:x` and `/@tab:x` stay text. */
const REFERENCE = new RegExp(`(\\[)?(?<![A-Za-z0-9_./\\\\-])@(eq|fig|tab|sec|fn|page):(${NAME})(\\])?`, 'g');
const FIRST_MARK = 0xe100;
const MARKS = /[-]/g;

interface Citation {
  kind: ReferenceKind;
  label: string;
  bracketed: boolean;
  line: number;
}

export interface Labelled {
  /** The Markdown with references replaced by marks, and labels taken out. */
  source: string;
  /** By the mark that stands for each. */
  citations: Map<string, Citation>;
  /** By the line (from 1) of the image, of the table's first row and of the heading. */
  figures: Map<number, string>;
  /** The width written after a picture, `{width=4in}`, by the line of the picture. */
  widths: Map<number, string>;
  tables: Map<number, { label: string; caption: string; position: 'above' | 'below' }>;
  sections: Map<number, string>;
  /** `kind:label` of everything this Markdown labels. */
  defined: Set<string>;
}

function failAt(line: number, what: string, remedy: string): never {
  throw toError('E_VALIDATION', `line ${line}: ${what}`, remedy);
}

/** Takes labels and references out of the Markdown. Code stays as written, and every line keeps its number. */
export function readReferences(markdown: string): Labelled {
  const lines = markdown.split('\n');
  const out: Labelled = { source: '', citations: new Map(), figures: new Map(), widths: new Map(), tables: new Map(), sections: new Map(), defined: new Set() };
  const define = (kind: string, label: string, line: number): string => {
    const key = `${kind}:${label.toLowerCase().replace(/[-:]/g, '_')}`;
    if (out.defined.has(key)) failAt(line, `the label '${kind}:${label}' is used twice`, 'give each thing its own label; labels do not differ by case, and - and : count as _.');
    out.defined.add(key);
    return label;
  };
  const footnotes = new Map<string, number>();
  const inCode: boolean[] = [];
  let fence: string | null = null;
  let math = false;
  for (let i = 0; i < lines.length; i++) {
    const marker = /^\s{0,3}(`{3,}|~{3,})/.exec(lines[i])?.[1];
    if (fence) {
      inCode[i] = true;
      if (marker && marker.startsWith(fence)) fence = null;
      continue;
    }
    if (marker) {
      fence = marker;
      inCode[i] = true;
      continue;
    }
    const note = /^\[\^([^\]]+)\]:/.exec(lines[i]);
    if (note && !footnotes.has(note[1])) footnotes.set(note[1], i + 1);
  }

  const labelsOfMath = (text: string, line: number): void => {
    for (const [, name] of text.matchAll(/\\label\{(?:eq:)?([^}]*)\}/g)) define('eq', name, line);
  };

  // Labels.
  let open: number | null = null;
  for (let i = 0; i < lines.length; i++) {
    if (inCode[i]) continue;
    const line = i + 1;
    let text = lines[i];
    // A block of math: `{#eq:name}` after its end goes inside it, as `\label{eq:name}`.
    const oneLine = /^\s*(\$\$|\\\[)(.+?)(\$\$|\\\])\s*\{#eq:([^}]*)\}\s*$/.exec(text);
    if (oneLine && !math) {
      lines[i] = `${oneLine[1]}${oneLine[2]} \\label{eq:${oneLine[4]}}${oneLine[3]}`;
      labelsOfMath(lines[i], line);
      continue;
    }
    if (/^\s*(\$\$|\\\[)\s*$/.test(text) && !math) {
      math = true;
      open = i;
      continue;
    }
    if (math) {
      const end = /^\s*(\$\$|\\\])\s*(?:\{#eq:([^}]*)\})?\s*$/.exec(text);
      if (end) {
        math = false;
        if (end[2] !== undefined && open !== null && i - 1 > open) {
          lines[i - 1] += ` \\label{eq:${end[2]}}`;
          lines[i] = end[1];
          labelsOfMath(lines[i - 1].slice(lines[i - 1].lastIndexOf('\\label{')), line);
        }
      } else labelsOfMath(text, line);
      continue;
    }
    if (/^\s*(\$\$.+\$\$|\\\[.+\\\])\s*$/.test(text)) {
      labelsOfMath(text, line);
      continue;
    }
    const heading = /^(\s{0,3}#{1,6}\s+.*?)\s*\{#sec:([^}]*)\}\s*(#*)\s*$/.exec(text);
    if (heading) {
      out.sections.set(line, define('sec', heading[2], line));
      lines[i] = heading[1];
      continue;
    }
    // What stands in braces after a picture, or alone on the line below it: `{#fig:name width=4in}`.
    const after = /^(\s{0,3}!\[(?:[^[\]]|\[[^[\]]*\])*\]\(.*\))\s*\{((?:#fig:|width=)[^{}]*)\}\s*$/.exec(text);
    const below = /^\s{0,3}\{((?:#fig:|width=)[^{}]*)\}\s*$/.exec(text);
    const picture = after ? i : below && /^\s{0,3}!\[(?:[^[\]]|\[[^[\]]*\])*\]\(.*\)\s*$/.test(lines[i - 1] ?? '') ? i - 1 : undefined;
    if (picture !== undefined) {
      for (const part of (after ? after[2] : below![1]).trim().split(/\s+/)) {
        if (part.startsWith('#fig:')) out.figures.set(picture + 1, define('fig', part.slice('#fig:'.length), line));
        else if (part.startsWith('width=') && part.length > 'width='.length) out.widths.set(picture + 1, part.slice('width='.length));
        else failAt(line, `'${part}' is not something a picture takes`, 'write {#fig:name}, {width=4in} (a length, a percentage, text or page) or both.');
      }
      lines[i] = after ? after[1] : '';
      continue;
    }
    const caption = /^Table:\s*(.*?)\s*\{#tab:([^}]*)\}\s*$/.exec(text);
    if (caption) {
      // The table is the next block, or the one before.
      let at = i + 1;
      while (at < lines.length && lines[at].trim() === '') at++;
      let position: 'above' | 'below' = 'above';
      if (!lines[at]?.trimStart().startsWith('|')) {
        at = i - 1;
        while (at >= 0 && lines[at].trim() === '') at--;
        if (!lines[at]?.trimStart().startsWith('|')) failAt(line, 'there is no table next to this caption', 'write the Table: line just before or just after its table.');
        while (at > 0 && lines[at - 1].trimStart().startsWith('|')) at--;
        position = 'below';
      }
      out.tables.set(at + 1, { label: define('tab', caption[2], line), caption: caption[1], position });
      lines[i] = '';
      continue;
    }
    text = lines[i];
    const stray = /\{#(eq|fig|tab|sec):[^}]*\}/.exec(text.replace(/`[^`]*`/g, ''));
    if (stray) {
      failAt(line, `'${stray[0]}' does not label anything here`, 'eq goes after a $$ block, fig at the end of an image line or on the line below it, tab in a "Table: text {#tab:name}" line, sec after a heading.');
    }
  }

  // References, outside code. A mark is a private-use character that the text does not use already (icon fonts do use them).
  let code = FIRST_MARK;
  const nextMark = (): string => {
    while (markdown.includes(String.fromCharCode(code))) code++;
    return String.fromCharCode(code++);
  };
  for (let i = 0; i < lines.length; i++) {
    if (inCode[i]) continue;
    lines[i] = lines[i].split(/(`+[^`]*`+)/).map((part, n) => (n % 2 === 1 ? part : part.replace(REFERENCE, (all, open: string | undefined, kind: ReferenceKind, label: string, close: string | undefined) => {
      // A citation of the same key keeps its meaning.
      if (open && close && lines.some((other) => other.replace(/^ {1,3}/, '').startsWith(`[@${kind}:${label}]:`))) return all;
      const mark = nextMark();
      out.citations.set(mark, { kind, label, bracketed: !!(open && close), line: i + 1 });
      return `${open && !close ? '[' : ''}${mark}${close && !open ? ']' : ''}`;
    }))).join('');
  }
  for (const [label, line] of footnotes) if (new RegExp(`^${NAME}$`).test(label)) define('fn', label, line);
  out.source = lines.join('\n');
  return out;
}

/** The kind of thing a `@page:` reference names: whatever carries the label. */
function kindOfLabel(label: string, defined: Set<string>): ReferenceKind | undefined {
  const key = label.toLowerCase().replace(/[-:]/g, '_');
  return (['eq', 'fig', 'tab', 'sec', 'fn'] as const).find((kind) => defined.has(`${kind}:${key}`));
}

/** The `insertRef` operations for every mark that the compiled operations carry; they go after everything they can cite. */
export function referenceOperations(operations: Operation[], read: Labelled): Operation[] {
  if (read.citations.size === 0) return [];
  const found = new Set<string>();
  const out: Operation[] = [];
  const cite = (anchor: string, value: unknown): void => {
    for (const [mark] of JSON.stringify(value ?? '').matchAll(MARKS)) {
      const citation = read.citations.get(mark);
      if (!citation || found.has(mark)) continue;
      const named = citation.kind === 'page' ? kindOfLabel(citation.label, read.defined) : citation.kind;
      const key = `${named}:${citation.label.toLowerCase().replace(/[-:]/g, '_')}`;
      if (!named || !read.defined.has(key)) {
        const known = [...read.defined].slice(0, 12).join(', ') || 'none';
        failAt(citation.line, `nothing is labelled '${citation.kind}:${citation.label}'`, `label it first; labels in this text: ${known}. Write \\@ for a plain @.`);
      }
      found.add(mark);
      const format = citation.kind === 'page' ? 'page' : citation.bracketed ? 'bracketed' : undefined;
      out.push({ action: 'field', operation: 'insertRef', anchor, kind: named, label: citation.label, params: { mdMark: mark }, ...(format ? { format } : {}) } as unknown as Operation);
    }
  };
  for (const op of operations as unknown as Array<Record<string, unknown>>) {
    if (op.action !== 'insert') continue;
    if (op.type === 'table') {
      const rows = [op.headers, ...((op.rows as unknown[][] | undefined) ?? [])] as unknown[][];
      rows.forEach((row, r) => (row ?? []).forEach((cell, c) => cite(`${String(op.id)}:r${r + 1}c${c + 1}`, cell)));
    } else if (op.type === 'paragraph') {
      cite(String(op.id), [op.text, op.segments, op.runs]);
    }
  }
  const lost = [...read.citations].find(([mark]) => !found.has(mark));
  if (lost) {
    const [, citation] = lost;
    failAt(citation.line, `'@${citation.kind}:${citation.label}' cannot go here`, 'cite from a paragraph, a heading, a list item or a table cell.');
  }
  return out;
}
