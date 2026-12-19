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
import { isInFallback, textWithRevisions, visibleText } from './ooxml/paragraph-text';
import { inlineFormulas, isDeletedMath } from './ooxml/math-text';
import { tableCellParagraphs } from './operations/base';
import { headingOfNode } from './heading-style';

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
  /** For a header or footer paragraph: its stable id, the same on every read and after a save and reload. */
  paragraphId?: string;
  /** For a comment: the id of the comment. `nodeId` is then the node the comment is attached to. */
  commentId?: string;
  /** For a table: the address of the cell, such as `t_3F2A9C1B:r2c3` (`:p2` when the cell has several paragraphs). */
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

/** A hit as the tools report it (MCP `search_content`, `AgentToolkit`). */
export interface SearchMatch {
  /** The node to use as a target (or `comment:<id>` for a comment); absent for a header, footer or note that no body node holds. */
  id?: string;
  /** For a comment: the node it is attached to. */
  nodeId?: string;
  /** For a header or footer paragraph: its stable id, the same on every read and after a save and reload. */
  paragraphId?: string;
  /** For a table: the address of the cell that holds the match, such as `t_3F2A9C1B:r3c1`. */
  cell?: string;
  part: string;
  kind: string;
  headingPath: string[];
  preview: string;
  match: { start: number; end: number };
  revision?: 'deleted' | 'inserted' | 'changed';
}

/** The hits in the shape that every tool reports: `id` is the target to pass to an edit, `comment:<id>` for a comment. One function, so that the tools cannot drift apart. */
export function searchMatches(hits: readonly SearchHit[]): SearchMatch[] {
  return hits.map((h) => {
    const id = h.commentId !== undefined ? `comment:${h.commentId}` : h.nodeId;
    return {
      ...(id ? { id } : {}),
      ...(h.commentId !== undefined && h.nodeId ? { nodeId: h.nodeId } : {}),
      ...(h.cell ? { cell: h.cell } : {}),
      ...(h.paragraphId ? { paragraphId: h.paragraphId } : {}),
      part: h.part,
      kind: h.kind,
      headingPath: h.headingPath,
      preview: h.preview,
      match: h.match,
      ...(h.revision ? { revision: h.revision } : {}),
    };
  });
}

export interface SearchResult {
  /** All hits, not only the ones in this page. */
  total: number;
  hits: SearchHit[];
  /** The offset to ask for next, when there are more hits. */
  nextOffset?: number;
}

export interface SearchUnit {
  /** The inline formulas of a paragraph, each at its place in `text`; a preview shows them. */
  formulas?: { at: number; text: string }[];
  nodeId?: string;
  paragraphId?: string;
  commentId?: string;
  cell?: string;
  part: string;
  headingPath: string[];
  /** The path including the heading that the unit is, for the section filter. */
  sectionPath?: string[];
  text: string;
  kind: string;
  revision?: SearchHit['revision'];
  /** The paragraph that the unit was read from, for a paragraph, cell, header, footer or note unit. */
  source?: Element;
}

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/**
 * Word writes a text box twice: in `mc:Choice` for a reader that understands it, and in `mc:Fallback` for one that does not. Only the first is the
 * text of the document, so a search reads a copy of the paragraph without the fallback, and a word in a text box gives one hit.
 */
function withoutFallback(p: Element): Element {
  if (p.getElementsByTagName('mc:Fallback').length === 0) return p;
  const copy = p.cloneNode(true) as Element;
  for (const fallback of Array.from(copy.getElementsByTagName('mc:Fallback'))) fallback.parentNode?.removeChild(fallback);
  return copy;
}

function paragraphUnit(source: Element, part: string, base: Omit<SearchUnit, 'text' | 'part' | 'revision'>, includeDeleted: boolean): SearchUnit | null {
  const p = withoutFallback(source);
  if (includeDeleted) {
    const { text, revision } = textWithRevisions(p);
    return text ? { ...base, part, text, source, ...(revision ? { revision } : {}) } : null;
  }
  const text = visibleText(p);
  if (!text) return null;
  // The formulas are matched as units of their own; the preview of the words shows them, so that a sentence has no hole.
  const formulas = p.getElementsByTagName('m:oMath').length > 0 ? inlineFormulas(p) : [];
  return { ...base, part, text, source, ...(formulas.length ? { formulas } : {}) };
}

/** What a paragraph holds besides its text, as units of their own: its equations and the charts that it carries. */
type Extras = { relationshipsOf: (part: string) => Record<string, string> | undefined; parser: DocxParser };

function equationUnits(p: Element, part: string, base: Omit<SearchUnit, 'text' | 'part' | 'revision' | 'kind'>, includeDeleted: boolean): SearchUnit[] {
  const out: SearchUnit[] = [];
  for (const m of Array.from(p.getElementsByTagName('m:oMath'))) {
    // The second copy of a text box holds the same formula.
    if (isInFallback(m as Element)) continue;
    const texts = Array.from(m.getElementsByTagName('m:t'));
    const live = texts.filter((t) => !isDeletedMath(t));
    const removed = isDeletedMath(m) || (texts.length > 0 && live.length === 0);
    if (removed && !includeDeleted) continue;
    const text = (includeDeleted ? texts : live).map((t) => t.textContent ?? '').join('');
    if (text) out.push({ ...base, part, text, kind: 'equation', ...(removed ? { revision: 'deleted' as const } : {}) });
  }
  return out;
}

/** The text of the charts that a paragraph carries (its `c:chart` references), read from the chart parts. */
function chartUnitsOfParagraph(p: Element, part: string, base: Omit<SearchUnit, 'text' | 'part' | 'revision' | 'kind'>, extras: Extras): SearchUnit[] {
  const out: SearchUnit[] = [];
  for (const chart of Array.from(p.getElementsByTagName('c:chart'))) {
    const rId = chart.getAttribute('r:id');
    const target = rId ? extras.relationshipsOf(part)?.[rId] : undefined;
    if (!target) continue;
    const chartPart = `word/${target.replace(/^\/?word\//, '')}`;
    const xml = extras.parser.getZipAdapter().readTextOrNull(chartPart);
    if (!xml) continue;
    const doc = parseXml(xml);
    for (const el of Array.from(doc.getElementsByTagName('*'))) {
      if (el.tagName !== 'a:t' && el.tagName !== 'c:v') continue;
      const text = el.textContent ?? '';
      if (text) out.push({ ...base, part: chartPart, text, kind: 'chart' });
    }
  }
  return out;
}

/** The units of a paragraph besides its text. */
function extraUnits(p: Element, part: string, base: Omit<SearchUnit, 'text' | 'part' | 'revision' | 'kind'>, includeDeleted: boolean, extras: Extras): SearchUnit[] {
  return [...equationUnits(p, part, base, includeDeleted), ...chartUnitsOfParagraph(p, part, base, extras)];
}

/** The cells of a table, with the address of each paragraph that an edit can use. */
function tableUnits(node: Node, part: string, headingPath: string[], includeDeleted: boolean, extras: Extras): SearchUnit[] {
  const out: SearchUnit[] = [];
  for (const { address, paragraph, row } of tableCellParagraphs(node)) {
    out.push(...extraUnits(paragraph, part, { nodeId: node.id, cell: address, headingPath }, includeDeleted, extras));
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
      out.push(...extraUnits(p, part, { nodeId: node.id, ...(host ? { cell: host } : {}), headingPath }, includeDeleted, extras));
      // The cell address names a paragraph of the outer cell only: a paragraph of the inner table is named by its own id.
      const paragraphId = p.getAttribute('data-astra-id') || p.getAttribute('w14:paraId') || undefined;
      const unit = paragraphUnit(p, part, { nodeId: node.id, ...(host ? { cell: host } : {}), ...(paragraphId ? { paragraphId } : {}), headingPath, kind: 'cell' }, includeDeleted);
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
function noteParagraphs(parser: DocxParser, part: string, tag: string, ids: readonly string[]): Map<string, Array<{ p: Element; paragraphId?: string }>> {
  const out = new Map<string, Array<{ p: Element; paragraphId?: string }>>();
  const xml = parser.getZipAdapter().readTextOrNull(part);
  if (!xml) return out;
  const doc = parseXml(xml);
  const all = Array.from(doc.getElementsByTagNameNS(W, 'p'));
  for (const note of Array.from(doc.getElementsByTagNameNS(W, tag))) {
    if (note.getAttributeNS(W, 'type') && note.getAttributeNS(W, 'type') !== 'normal') continue;
    const id = note.getAttributeNS(W, 'id') || note.getAttribute('w:id');
    if (id) out.set(id, Array.from(note.getElementsByTagNameNS(W, 'p')).map((p) => ({ p, ...(ids[all.indexOf(p)] ? { paragraphId: ids[all.indexOf(p)] } : {}) })));
  }
  return out;
}

/** The units of text of the document, in reading order. Search reads them, and so does the placeholder listing. */
export function collectUnits(parser: DocxParser, ast: DocumentAST, options: Required<Pick<SearchOptions, 'scope' | 'includeDeleted'>>): SearchUnit[] {
  const units: SearchUnit[] = [];
  const { scope, includeDeleted } = options;
  const wantBody = scope !== 'comments';
  const wantComments = scope === 'comments' || scope === 'all';
  const stack: { level: number; text: string }[] = [];
  const pathOf = (): string[] => stack.map((h) => h.text);
  const hostOfFootnote = new Map<string, { nodeId: string; headingPath: string[] }>();
  const hostOfEndnote = new Map<string, { nodeId: string; headingPath: string[] }>();
  const hostOfNode = new Map<string, string[]>();
  const partRels = new Map<string, Record<string, string>>();
  /** The targets of the relationships of a part, by relationship id. The document's come from the tree, the others from the package. */
  const relationshipsOf = (part: string): Record<string, string> | undefined => {
    if (part === 'word/document.xml') return Object.fromEntries(Object.entries(ast.relationships).map(([id, rel]) => [id, rel.target]));
    const cached = partRels.get(part);
    if (cached) return cached;
    const name = part.slice(part.lastIndexOf('/') + 1);
    const xml = parser.getZipAdapter().readTextOrNull(`word/_rels/${name}.rels`);
    const map: Record<string, string> = {};
    if (xml) {
      for (const rel of Array.from(parseXml(xml).getElementsByTagName('Relationship'))) {
        const id = rel.getAttribute('Id');
        const target = rel.getAttribute('Target');
        if (id && target) map[id] = target;
      }
    }
    partRels.set(part, map);
    return map;
  };
  const extras: Extras = { relationshipsOf, parser };

  for (const section of ast.sections) {
    for (const node of section.nodes) {
      const el = node.xml as Element | undefined;
      let isHeading = false;
      const heading = headingOfNode(node);
      if (heading) {
        const text = node.metadata.text.trim();
        if (text) {
          while (stack.length > 0 && stack[stack.length - 1].level >= heading.level) stack.pop();
          stack.push({ level: heading.level, text });
          isHeading = true;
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
        units.push(...tableUnits(node, 'word/document.xml', headingPath, includeDeleted, extras));
        continue;
      }
      if (el.tagName === 'w:p') {
        const unit = paragraphUnit(el, 'word/document.xml', { nodeId: node.id, headingPath, sectionPath: fullPath, kind: 'paragraph' }, includeDeleted);
        if (unit) units.push(unit);
        units.push(...extraUnits(el, 'word/document.xml', { nodeId: node.id, headingPath }, includeDeleted, extras).filter((u) => u.kind === 'equation'));
      }
      for (const text of chartTexts(node)) units.push({ nodeId: node.id, part: 'word/document.xml', headingPath, text, kind: 'chart' });
    }
  }

  if (wantBody) {
    const zip = parser.getZipAdapter();
    const names = (zip.entryNames?.() ?? []).slice().sort((a, b) => a.localeCompare(b, 'en', { numeric: true }));
    const headerFooterIds = new Map(parser.getHeaderFooterParagraphIds().map((p) => [p.part, p.ids] as const));
    for (const part of names) {
      const kind = /^word\/header\d*\.xml$/.test(part) ? 'header' : /^word\/footer\d*\.xml$/.test(part) ? 'footer' : null;
      if (!kind) continue;
      const xml = zip.readTextOrNull(part);
      if (!xml) continue;
      const ids = headerFooterIds.get(part) ?? [];
      Array.from(parseXml(xml).getElementsByTagNameNS(W, 'p')).forEach((p, index) => {
        const base = { headingPath: [] as string[], ...(ids[index] ? { paragraphId: ids[index] } : {}) };
        units.push(...extraUnits(p, part, base, includeDeleted, extras));
        const unit = paragraphUnit(p, part, { ...base, kind }, includeDeleted);
        if (unit) units.push(unit);
      });
    }
    const noteIds = new Map(parser.getNoteParagraphIds().map((n) => [n.part, n.ids] as const));
    for (const [part, tag, hosts, kind] of [
      ['word/footnotes.xml', 'footnote', hostOfFootnote, 'footnote'],
      ['word/endnotes.xml', 'endnote', hostOfEndnote, 'endnote'],
    ] as const) {
      for (const [id, paragraphs] of noteParagraphs(parser, part, tag, noteIds.get(part) ?? [])) {
        const host = hosts.get(id);
        for (const { p, paragraphId } of paragraphs) {
          const base = { ...(host ? { nodeId: host.nodeId } : {}), headingPath: host?.headingPath ?? [], ...(paragraphId ? { paragraphId } : {}) };
          units.push(...extraUnits(p, part, base, includeDeleted, extras));
          const unit = paragraphUnit(p, part, { ...base, kind }, includeDeleted);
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

/**
 * One `exec` of a user's pattern. Node runs a runaway pattern until the time budget stops the thread. Bun, which the standalone program runs on, gives up
 * on its own after about half a second on a fast machine and answers "no match", which is not a result. So a slow "no match" there is run once more, and
 * when it is slow again the pattern counts as stopped. A string, because it is part of the code of the worker thread.
 */
export const GUARDED_EXEC_SOURCE = `function (re, text, silentLimit, now) {
  const at = re.lastIndex;
  for (let attempt = 0; attempt < 2; attempt++) {
    re.lastIndex = at;
    const started = now();
    const match = re.exec(text);
    if (match !== null || !silentLimit || now() - started < 100) return match;
  }
  return 'gave-up';
}`;

/**
 * The code of the worker thread. It takes `worker_threads` from the process rather than with `require`, so that it runs the same when the host
 * process was started as an ES module (`node --input-type=module`, which a worker made from a string would otherwise inherit) and in a
 * single-file program.
 */
const WORKER_SOURCE = `
const wt = (globalThis.process && process.getBuiltinModule) ? process.getBuiltinModule('node:worker_threads') : require('node:worker_threads');
const { parentPort } = wt;
const exec = ${GUARDED_EXEC_SOURCE};
const silentLimit = !!(globalThis.process && process.versions && process.versions.bun);
parentPort.on('message', ({ id, texts, source, flags }) => {
  try {
    const re = new RegExp(source, flags + 'g');
    const out = [];
    for (let i = 0; i < texts.length; i++) {
      const text = texts[i];
      re.lastIndex = 0;
      let m;
      while ((m = exec(re, text, silentLimit, Date.now)) !== null) {
        if (m === 'gave-up') { parentPort.postMessage({ id, gaveUp: true }); return; }
        if (m[0].length > 0) { out.push([i, m.index, m.index + m[0].length]); break; }
        re.lastIndex = m.index + 1;
        if (re.lastIndex > text.length) break;
      }
    }
    parentPort.postMessage({ id, found: out });
  } catch (err) {
    parentPort.postMessage({ id, error: String(err && err.message ? err.message : err) });
  }
});
`;

type Found = [index: number, start: number, end: number];
type WorkerReply = { id: number; found?: Found[]; error?: string; gaveUp?: boolean };

/** One worker thread serves every regular-expression search of the process; it is started on the first one and stopped when a search runs too long. */
let shared: { worker: Worker; online: Promise<void> } | null = null;
let nextRequest = 1;
/** Searches that wait for the worker now. */
let busy = 0;

function sharedWorker(): { worker: Worker; online: Promise<void> } {
  if (shared) return shared;
  const worker = new Worker(WORKER_SOURCE, { eval: true });
  // An idle worker never keeps the process alive: a program that has finished its work exits without stopping it. A search in progress does (see `findInWorker`).
  worker.unref();
  const online = new Promise<void>((resolve, reject) => {
    worker.once('online', () => resolve());
    worker.once('error', reject);
  });
  const entry = { worker, online };
  const drop = (): void => {
    if (shared === entry) shared = null;
  };
  worker.once('exit', drop);
  worker.once('error', drop);
  shared = entry;
  return entry;
}

const stoppedPattern = (): Error =>
  toError('E_QUOTA', 'search: the regular expression took too long and was stopped.', 'Use a simpler pattern, or omit regex to search for the words themselves.');

/**
 * Runs the pattern in a worker thread. A search that takes longer than `timeoutMs` stops the thread (the next search starts a new one), so a pattern
 * that never finishes cannot hold the caller. The time for starting the thread is not counted against the search.
 */
async function findInWorker(texts: string[], source: string, flags: string, timeoutMs: number): Promise<Found[]> {
  // Checked here, so that a bad pattern is a validation error and a failure of the thread is not mistaken for one.
  try {
    new RegExp(source, flags);
  } catch (err) {
    throw toError('E_VALIDATION', `search: invalid regular expression (${(err as Error).message}).`, 'Fix the regular-expression syntax and retry, or omit regex to search for the words themselves.');
  }
  let entry = sharedWorker();
  // While a search waits for the thread, the thread keeps the process alive; when none waits, it does not.
  entry.worker.ref();
  busy += 1;
  const settleBusy = (): void => {
    busy -= 1;
    if (busy === 0) entry.worker.unref();
  };
  try {
    await entry.online;
  } catch (err) {
    settleBusy();
    shared = null;
    throw toError('E_STATE', `search: the regular-expression worker could not start (${(err as Error).message}).`, 'Retry, or omit regex to search for the words themselves.');
  }
  entry = shared ?? entry;
  const { worker } = entry;
  const id = nextRequest++;
  return new Promise<Found[]>((resolve, reject) => {
    let settled = false;
    const finish = (action: () => void): void => {
      if (settled) return;
      settled = true;
      settleBusy();
      clearTimeout(timer);
      worker.off('message', onMessage);
      worker.off('error', onError);
      worker.off('exit', onExit);
      action();
    };
    const onMessage = (reply: WorkerReply): void => {
      if (reply.id !== id) return;
      if (reply.gaveUp) return finish(() => reject(stoppedPattern()));
      finish(() => (reply.error !== undefined ? reject(toError('E_VALIDATION', `search: invalid regular expression (${reply.error}).`, 'Fix the regular-expression syntax and retry, or omit regex to search for the words themselves.')) : resolve(reply.found ?? [])));
    };
    const onError = (err: Error): void => finish(() => reject(toError('E_STATE', `search: the regular-expression worker failed (${err.message}).`, 'Retry, or omit regex to search for the words themselves.')));
    const onExit = (): void => finish(() => reject(toError('E_STATE', 'search: the regular-expression worker stopped.', 'Retry, or omit regex to search for the words themselves.')));
    const timer = setTimeout(() => {
      finish(() => {
        if (shared === entry) shared = null;
        void worker.terminate();
        reject(stoppedPattern());
      });
    }, timeoutMs);
    worker.on('message', onMessage);
    worker.on('error', onError);
    worker.on('exit', onExit);
    worker.postMessage({ id, texts, source, flags });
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

/** The text of a unit with its formulas where they stand, and the match at its place in that text. */
function withFormulas(unit: SearchUnit, start: number, end: number): { text: string; start: number; end: number } {
  const formulas = unit.formulas ?? [];
  let text = unit.text;
  for (const formula of [...formulas].reverse()) text = text.slice(0, formula.at) + formula.text + text.slice(formula.at);
  const before = (limit: number): number => formulas.reduce((sum, formula) => (formula.at < limit ? sum + formula.text.length : sum), 0);
  return { text, start: start + before(start + 1), end: end + before(end) };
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
    const shown = withFormulas(unit, start, end);
    const { preview, match } = previewOf(shown.text, shown.start, shown.end);
    return {
      ...(unit.nodeId ? { nodeId: unit.nodeId } : {}),
      ...(unit.paragraphId ? { paragraphId: unit.paragraphId } : {}),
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
