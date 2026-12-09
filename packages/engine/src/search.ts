/**
 * One search over a whole document. The body, table cells, headers, footers, footnotes, endnotes, charts and equations
 * are read as units of text; comments join when the scope asks for them. Plain and regular-expression search read the
 * same units, so the same words give the same hits.
 */
import { Worker } from 'node:worker_threads';
import type { DocumentAST, Node } from './ast';
import type { DocxParser } from './parser';
import { toError } from './errors';
import { DOMParser } from './ooxml/dom-parser';
import { characterOf, visibleText } from './ooxml/paragraph-text';
import { tableCellParagraphs } from './operations/base';
import { headingLevelOfStyleId, ownParagraphStyleId } from './heading-style';

/** A regular-expression query is refused when it is longer than this. */
export const SEARCH_REGEX_MAX_PATTERN = 200;
/** The time one regular-expression search may take before it is stopped. */
export const SEARCH_REGEX_TIME_BUDGET_MS = 500;
/** The most hits one call returns, whatever `limit` says. */
export const SEARCH_MAX_LIMIT = 500;
export const SEARCH_DEFAULT_LIMIT = 50;
const PREVIEW_AROUND = 100;

export type SearchScope = 'body' | 'comments' | 'all';

export interface SearchOptions {
  /** Read the query as a JavaScript regular expression. */
  regex?: boolean;
  caseSensitive?: boolean;
  /**
   * `body` is everything except comments, `comments` is only comments, `all` is both. The default is `body`.
   */
  scope?: SearchScope;
  /** Keep only hits below a heading whose text holds this text (any case). */
  section?: string;
  /** Also read text that a tracked change deleted. Such hits say `revision: 'deleted'`. */
  includeDeleted?: boolean;
  offset?: number;
  limit?: number;
  /** The time a regular-expression search may take. The default is `SEARCH_REGEX_TIME_BUDGET_MS`. */
  timeoutMs?: number;
}

export interface SearchHit {
  /** The body node that holds the match, or that a note, comment or chart belongs to. Usable as an edit target. */
  nodeId?: string;
  /** For a comment: the id of the comment. `nodeId` is then the node the comment is attached to. */
  commentId?: string;
  /** For a table: the address of the cell, such as `t_001:r2c3` (`:p2` when the cell has several paragraphs). */
  cell?: string;
  /** The package part that holds the text. */
  part: string;
  /** The headings above the hit, outermost first. */
  headingPath: string[];
  /** The text around the match. */
  preview: string;
  /** Where the match is inside `preview`. */
  match: { start: number; end: number };
  /** Set when a tracked change touches the text. */
  revision?: 'deleted' | 'inserted' | 'changed';
  /** The kind of unit: a paragraph, a table cell, a note, a header, a footer, a comment, a chart or an equation. */
  kind: string;
}

export interface SearchResult {
  /** All hits, not only the ones in this page. */
  total: number;
  hits: SearchHit[];
  /** The offset to ask for next, when there are more hits. */
  nextOffset?: number;
}

interface Unit {
  nodeId?: string;
  commentId?: string;
  cell?: string;
  part: string;
  headingPath: string[];
  /** The path including the heading that the unit is, for the section filter. */
  sectionPath?: string[];
  text: string;
  kind: string;
  revision?: SearchHit['revision'];
}

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const ancestors = (el: Element, tag: string): Element | null => {
  for (let node = el.parentNode; node && node.nodeType === 1; node = node.parentNode) if ((node as Element).tagName === tag) return node as Element;
  return null;
};

/** The text of a paragraph with the text of deletions in place, and which kind of change it holds. */
function textWithDeleted(root: Element): { text: string; revision?: SearchHit['revision'] } {
  let text = '';
  let visible = 0;
  let removed = 0;
  let inserted = 0;
  const all = root.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const el = all[i] as Element;
    if (el.tagName === 'w:delText') {
      const t = el.textContent ?? '';
      text += t;
      removed += t.length;
      continue;
    }
    if ((el.parentNode as Element | null)?.tagName !== 'w:r') continue;
    const character = characterOf(el);
    if (character === null) continue;
    text += character;
    const inDeletion = !!ancestors(el, 'w:del') || !!ancestors(el, 'w:moveFrom');
    if (inDeletion) removed += character.length;
    else {
      visible += character.length;
      if (ancestors(el, 'w:ins') || ancestors(el, 'w:moveTo')) inserted += character.length;
    }
  }
  if (removed > 0 && visible === 0) return { text, revision: 'deleted' };
  if (removed > 0) return { text, revision: 'changed' };
  if (inserted > 0 && inserted === visible) return { text, revision: 'inserted' };
  if (inserted > 0) return { text, revision: 'changed' };
  return { text };
}

function paragraphUnit(p: Element, part: string, base: Omit<Unit, 'text' | 'part' | 'revision'>, includeDeleted: boolean): Unit | null {
  if (includeDeleted) {
    const { text, revision } = textWithDeleted(p);
    return text ? { ...base, part, text, ...(revision ? { revision } : {}) } : null;
  }
  const text = visibleText(p);
  return text ? { ...base, part, text } : null;
}

/** The cells of a table, with the address of each paragraph that an edit can use. */
function tableUnits(node: Node, part: string, headingPath: string[], includeDeleted: boolean): Unit[] {
  const out: Unit[] = [];
  for (const { address, paragraph, row } of tableCellParagraphs(node)) {
    const unit = paragraphUnit(paragraph, part, { nodeId: node.id, cell: address, headingPath, kind: 'cell' }, includeDeleted);
    if (!unit) continue;
    const marks = Array.from(row.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).tagName === 'w:trPr');
    if (includeDeleted && marks && Array.from(marks.childNodes).some((n) => n.nodeType === 1 && (n as Element).tagName === 'w:del')) unit.revision = 'deleted';
    out.push(unit);
  }
  // Text of a table inside a cell is read as text of that cell: the address of the cell is what an edit can reach.
  const addressOfCell = new Map<Element, string>();
  for (const { address, cell } of tableCellParagraphs(node)) if (!addressOfCell.has(cell)) addressOfCell.set(cell, address.replace(/:p\d+$/, ''));
  const tbl = node.xml as Element;
  const seen = new Set<Element>();
  for (const nested of Array.from(tbl.getElementsByTagName('w:tbl'))) {
    for (const p of Array.from(nested.getElementsByTagName('w:p'))) {
      if (seen.has(p)) continue;
      seen.add(p);
      let host: string | undefined;
      for (let up = nested.parentNode; up && !host; up = up.parentNode) host = addressOfCell.get(up as Element);
      const unit = paragraphUnit(p, part, { nodeId: node.id, ...(host ? { cell: host } : {}), headingPath, kind: 'cell' }, includeDeleted);
      if (unit) out.push(unit);
    }
  }
  return out;
}

/** The text of a chart node: title, categories and series, as it reads. */
function chartTexts(node: Node): string[] {
  const md = node.metadata as unknown as Record<string, unknown>;
  const chartData = md['chartData'] as Record<string, unknown> | undefined;
  const out: string[] = [];
  const push = (v: unknown): void => {
    if (typeof v === 'string' && v.length > 0) out.push(v);
    else if (typeof v === 'number' && Number.isFinite(v)) out.push(String(v));
  };
  push(chartData?.['title']);
  push(md['title']);
  const categories = chartData && Array.isArray(chartData['categories']) && (chartData['categories'] as unknown[]).length > 0 ? chartData['categories'] : md['categories'];
  if (Array.isArray(categories)) for (const c of categories) push(c);
  const series = chartData && Array.isArray(chartData['series']) && (chartData['series'] as unknown[]).length > 0 ? chartData['series'] : md['series'];
  if (Array.isArray(series)) {
    for (const s of series) {
      if (typeof s === 'string') push(s);
      else if (s && typeof s === 'object') {
        const rec = s as Record<string, unknown>;
        push(rec['name']);
        if (Array.isArray(rec['values'])) for (const v of rec['values'] as unknown[]) push(v);
      }
    }
  }
  return out;
}

const parseXml = (xml: string): Document => new DOMParser().parseFromString(xml, 'text/xml');

/** The paragraphs of the notes part (`w:footnote` or `w:endnote`), by note id. Separator notes are left out. */
function noteParagraphs(parser: DocxParser, part: string, tag: string): Map<string, Element[]> {
  const out = new Map<string, Element[]>();
  const xml = parser.getZipAdapter().readTextOrNull(part);
  if (!xml) return out;
  const doc = parseXml(xml);
  for (const note of Array.from(doc.getElementsByTagNameNS(W, tag))) {
    if (note.getAttributeNS(W, 'type') && note.getAttributeNS(W, 'type') !== 'normal') continue;
    const id = note.getAttributeNS(W, 'id') || note.getAttribute('w:id');
    if (id) out.set(id, Array.from(note.getElementsByTagNameNS(W, 'p')));
  }
  return out;
}

/** The units of the document in reading order. */
function collectUnits(parser: DocxParser, ast: DocumentAST, options: Required<Pick<SearchOptions, 'scope' | 'includeDeleted'>>): Unit[] {
  const units: Unit[] = [];
  const { scope, includeDeleted } = options;
  const wantBody = scope !== 'comments';
  const wantComments = scope === 'comments' || scope === 'all';
  const stack: { level: number; text: string }[] = [];
  const pathOf = (): string[] => stack.map((h) => h.text);
  const hostOfFootnote = new Map<string, { nodeId: string; headingPath: string[] }>();
  const hostOfEndnote = new Map<string, { nodeId: string; headingPath: string[] }>();
  const hostOfNode = new Map<string, string[]>();

  for (const section of ast.sections) {
    for (const node of section.nodes) {
      const el = node.xml as Element | undefined;
      let isHeading = false;
      if (el && el.tagName === 'w:p') {
        const level = headingLevelOfStyleId(ownParagraphStyleId(el));
        if (level !== null) {
          const text = visibleText(el).trim();
          if (text) {
            while (stack.length > 0 && stack[stack.length - 1].level >= level) stack.pop();
            stack.push({ level, text });
            isHeading = true;
          }
        }
      }
      const fullPath = pathOf();
      const headingPath = isHeading ? fullPath.slice(0, -1) : fullPath;
      hostOfNode.set(node.id, headingPath);
      if (!el || typeof el.getElementsByTagName !== 'function') continue;
      for (const ref of Array.from(el.getElementsByTagName('w:footnoteReference'))) {
        const id = ref.getAttribute('w:id');
        if (id) hostOfFootnote.set(id, { nodeId: node.id, headingPath });
      }
      for (const ref of Array.from(el.getElementsByTagName('w:endnoteReference'))) {
        const id = ref.getAttribute('w:id');
        if (id) hostOfEndnote.set(id, { nodeId: node.id, headingPath });
      }
      if (!wantBody) continue;
      if (el.tagName === 'w:tbl') {
        units.push(...tableUnits(node, 'word/document.xml', headingPath, includeDeleted));
        continue;
      }
      if (el.tagName === 'w:p') {
        const unit = paragraphUnit(el, 'word/document.xml', { nodeId: node.id, headingPath, sectionPath: fullPath, kind: 'paragraph' }, includeDeleted);
        if (unit) units.push(unit);
        for (const m of Array.from(el.getElementsByTagName('m:oMath'))) {
          const text = Array.from(m.getElementsByTagName('m:t')).map((t) => t.textContent ?? '').join('');
          if (text) units.push({ nodeId: node.id, part: 'word/document.xml', headingPath, text, kind: 'equation' });
        }
      }
      for (const text of chartTexts(node)) units.push({ nodeId: node.id, part: 'word/document.xml', headingPath, text, kind: 'chart' });
    }
  }

  if (wantBody) {
    const zip = parser.getZipAdapter();
    const names = (zip.entryNames?.() ?? []).slice().sort((a, b) => a.localeCompare(b, 'en', { numeric: true }));
    for (const part of names) {
      const kind = /^word\/header\d*\.xml$/.test(part) ? 'header' : /^word\/footer\d*\.xml$/.test(part) ? 'footer' : null;
      if (!kind) continue;
      const xml = zip.readTextOrNull(part);
      if (!xml) continue;
      for (const p of Array.from(parseXml(xml).getElementsByTagNameNS(W, 'p'))) {
        const unit = paragraphUnit(p, part, { headingPath: [], kind }, includeDeleted);
        if (unit) units.push(unit);
      }
    }
    for (const [part, tag, hosts, kind] of [
      ['word/footnotes.xml', 'footnote', hostOfFootnote, 'footnote'],
      ['word/endnotes.xml', 'endnote', hostOfEndnote, 'endnote'],
    ] as const) {
      for (const [id, paragraphs] of noteParagraphs(parser, part, tag)) {
        const host = hosts.get(id);
        for (const p of paragraphs) {
          const unit = paragraphUnit(p, part, { ...(host ? { nodeId: host.nodeId } : {}), headingPath: host?.headingPath ?? [], kind }, includeDeleted);
          if (unit) units.push(unit);
        }
      }
    }
  }

  if (wantComments) {
    for (const comment of parser.listPackageComments()) {
      const nodeId = (comment as { nodeId?: string }).nodeId;
      if (comment.text) units.push({ ...(nodeId ? { nodeId } : {}), commentId: String(comment.id), part: 'word/comments.xml', headingPath: nodeId ? hostOfNode.get(nodeId) ?? [] : [], text: comment.text, kind: 'comment' });
    }
  }
  return units;
}

const escapeRegex = (s: string): string => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

const WORKER_SOURCE = `
const { parentPort, workerData } = require('node:worker_threads');
const re = new RegExp(workerData.source, workerData.flags + 'g');
const out = [];
for (let i = 0; i < workerData.texts.length; i++) {
  const text = workerData.texts[i];
  re.lastIndex = 0;
  let m;
  while ((m = re.exec(text)) !== null) {
    if (m[0].length > 0) { out.push([i, m.index, m.index + m[0].length]); break; }
    re.lastIndex = m.index + 1;
    if (re.lastIndex > text.length) break;
  }
}
parentPort.postMessage(out);
`;

type Found = [index: number, start: number, end: number];

/** Runs the pattern in a worker thread that is stopped when it takes too long, so a pattern that never finishes cannot hold the caller. */
function findInWorker(texts: string[], source: string, flags: string, timeoutMs: number): Promise<Found[]> {
  return new Promise((resolve, reject) => {
    const worker = new Worker(WORKER_SOURCE, { eval: true, workerData: { texts, source, flags } });
    worker.unref();
    let settled = false;
    const finish = (action: () => void): void => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      void worker.terminate();
      action();
    };
    const timer = setTimeout(
      () => finish(() => reject(toError('E_QUOTA', 'search: the regular expression took too long and was stopped.', 'Use a simpler pattern, or omit regex to search for the words themselves.'))),
      timeoutMs,
    );
    worker.once('message', (found: Found[]) => finish(() => resolve(found)));
    worker.once('error', (err) => finish(() => reject(toError('E_VALIDATION', `search: invalid regular expression (${(err as Error).message}).`, 'Fix the regular-expression syntax and retry, or omit regex to search for the words themselves.'))));
  });
}

function findLiteral(texts: string[], source: string, flags: string): Found[] {
  const re = new RegExp(source, flags);
  const out: Found[] = [];
  texts.forEach((text, i) => {
    const m = re.exec(text);
    if (m && m[0].length > 0) out.push([i, m.index, m.index + m[0].length]);
  });
  return out;
}

function previewOf(text: string, start: number, end: number): { preview: string; match: { start: number; end: number } } {
  const from = Math.max(0, start - PREVIEW_AROUND);
  const to = Math.min(text.length, Math.max(end, start) + PREVIEW_AROUND);
  const lead = from > 0 ? '…' : '';
  const body = text.slice(from, to) + (to < text.length ? '…' : '');
  return { preview: lead + body, match: { start: lead.length + (start - from), end: lead.length + (end - from) } };
}

/**
 * Searches the document. Each paragraph, table cell, note, header, footer, comment, chart or equation gives at most one hit,
 * at its first match. Deleted text is left out unless `includeDeleted` is set.
 */
export async function searchDocument(parser: DocxParser, ast: DocumentAST, query: string, options: SearchOptions = {}): Promise<SearchResult> {
  if (typeof query !== 'string' || query.length === 0) throw toError('E_VALIDATION', 'search: the query is empty.', 'Pass the text to look for.');
  const scope = options.scope ?? 'body';
  const offset = Math.max(0, Math.floor(options.offset ?? 0));
  const limit = Math.min(SEARCH_MAX_LIMIT, Math.max(1, Math.floor(options.limit ?? SEARCH_DEFAULT_LIMIT)));
  const flags = options.caseSensitive ? '' : 'i';
  const source = options.regex ? query : escapeRegex(query);
  if (options.regex) {
    if (query.length > SEARCH_REGEX_MAX_PATTERN) {
      throw toError('E_VALIDATION', `search: the regular expression is longer than ${SEARCH_REGEX_MAX_PATTERN} characters.`, 'Use a shorter pattern.');
    }
    try {
      new RegExp(source, flags);
    } catch {
      throw toError('E_VALIDATION', 'search: invalid regular expression.', 'Fix the regular-expression syntax and retry, or omit regex to search for the words themselves.');
    }
  }

  let units = collectUnits(parser, ast, { scope, includeDeleted: options.includeDeleted === true });
  if (options.section) {
    const wanted = options.section.toLowerCase();
    units = units.filter((u) => (u.sectionPath ?? u.headingPath).some((h) => h.toLowerCase().includes(wanted)));
  }
  const texts = units.map((u) => u.text);
  const found = options.regex ? await findInWorker(texts, source, flags, options.timeoutMs ?? SEARCH_REGEX_TIME_BUDGET_MS) : findLiteral(texts, source, flags);

  const page = found.slice(offset, offset + limit);
  const hits: SearchHit[] = page.map(([index, start, end]) => {
    const unit = units[index];
    const { preview, match } = previewOf(unit.text, start, end);
    return {
      ...(unit.nodeId ? { nodeId: unit.nodeId } : {}),
      ...(unit.commentId !== undefined ? { commentId: unit.commentId } : {}),
      ...(unit.cell ? { cell: unit.cell } : {}),
      part: unit.part,
      headingPath: unit.headingPath,
      preview,
      match,
      ...(unit.revision ? { revision: unit.revision } : {}),
      kind: unit.kind,
    };
  });
  const next = offset + page.length;
  return { total: found.length, hits, ...(next < found.length ? { nextOffset: next } : {}) };
}
