/**
 * Page numbers of a table of contents, checked against LibreOffice's own layout.
 *
 * LibreOffice does not recalculate the page numbers of an imported table of contents, so a render prints the numbers
 * the file holds (ASTra writes estimates). For a render with LibreOffice the numbers are filled in on the temporary
 * copy that is drawn, the copy is drawn again, and the pages are compared: a table of contents is `verified` only when
 * the numbers it holds are the pages its headings are on in the final output. The user's file is never changed.
 *
 * How the layout is read: every heading an entry points at has a bookmark, and the render writes each bookmark as a
 * named destination of the PDF (the page it is on). One more bookmark at the start of every section gives the page
 * each section starts on, and with the section's numbering (start, format) the printed page number of any page.
 * That is the number Word prints too: roman front matter and a restart come out as they are on the page.
 */
import AdmZip from '../adm-zip-safe';
import { XMLSerializer } from '@xmldom/xmldom';
import { DOMParser } from '../ooxml/dom-parser';
import { destinationPage, readNamedDestinations } from './pdf-destinations';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** How far the page numbers of a table of contents can be trusted; see `TocReport`. */
export type TocStatus = 'verified' | 'unverified' | 'not-checked' | 'none';

/** An entry that could not be checked or whose number is not the page of its heading. */
export interface TocEntryIssue {
  /** The entry as it reads, without its page number. */
  entry: string;
  /** The number the file holds. */
  written?: string;
  /** The page number in the final layout, when it could be read. */
  actual?: string;
  problem: string;
}

/**
 * What a PDF export or a page preview says about the page numbers of a table of contents.
 * `verified`: every number is the printed page of its heading in the output. `unverified`: it is not (or could not be
 * checked); `reason` and `entries` say why. `not-checked`: Word drew the file, and Word calculates its own fields.
 * `none`: the document has no table of contents.
 */
export interface TocReport {
  status: TocStatus;
  reason?: string;
  /** The entries that are wrong or could not be checked (only for `unverified`). */
  entries?: TocEntryIssue[];
  /** How many times the document was drawn (only for LibreOffice and a document with a table of contents). */
  renders?: number;
}

const kids = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);
const local = (el: Element): string => el.localName ?? el.tagName.replace(/^.*:/, '');
const attr = (el: Element, name: string): string | null => el.getAttributeNS(W_NS, name) ?? el.getAttribute(`w:${name}`);

interface EntryRef {
  paragraph: Element;
  anchor: string | null;
  text: string;
  /** The w:t elements that hold the page number. */
  pageNodes: Element[];
  written: string;
}

function readMainPartName(zip: AdmZip): string {
  const rels = zip.readAsText('_rels/.rels');
  const m = /<Relationship\b[^>]*Type="[^"]*\/officeDocument"[^>]*>/i.exec(rels) ?? /<Relationship\b[^>]*Type='[^']*\/officeDocument'[^>]*>/i.exec(rels);
  const target = m ? /Target=["']([^"']+)["']/.exec(m[0])?.[1] : undefined;
  if (!target) return 'word/document.xml';
  return target.replace(/^\//, '').replace(/^(?!word\/)/, '');
}

/** The table of contents of a document: its entries, and the part that holds them. */
export class TocDocument {
  readonly entries: EntryRef[] = [];
  /** True when a table of contents field was found, whether or not its entries could be read. */
  hasToc = false;
  /** Reasons that a field's entries cannot be read (no paragraphs, a one-paragraph field). */
  readonly unreadable: string[] = [];
  private readonly zip: AdmZip;
  private readonly partName: string;
  private readonly dom: Document;

  constructor(docx: Buffer) {
    this.zip = new AdmZip(docx);
    this.partName = readMainPartName(this.zip);
    const xml = this.zip.readAsText(this.partName);
    this.dom = new DOMParser().parseFromString(xml, 'text/xml') as unknown as Document;
    this.scan();
  }

  private scan(): void {
    const body = this.dom.getElementsByTagNameNS(W_NS, 'body')[0];
    if (!body) return;
    // Fields nest and run across paragraphs: one stack for the whole document, read in order.
    const stack: Array<{ toc: boolean; instr: string; phase: 'instr' | 'result' }> = [];
    const tocActive = (): boolean => stack.some((f) => f.toc && f.phase === 'result');
    for (const simple of Array.from(this.dom.getElementsByTagNameNS(W_NS, 'fldSimple'))) {
      if (/^\s*TOC\b/i.test(attr(simple, 'instr') ?? '')) {
        this.hasToc = true;
        this.unreadable.push('a table of contents written as a one-paragraph field has no entries to read');
      }
    }
    for (const paragraph of Array.from(this.dom.getElementsByTagNameNS(W_NS, 'p'))) {
      let hasResult = false;
      let anchor: string | null = null;
      const pageref: Array<{ target: string; nodes: Element[]; open: boolean }> = [];
      const texts: Element[] = [];
      let lastTabAt = -1;
      const walk = (el: Element): void => {
        for (const child of kids(el)) {
          const name = local(child);
          if (name === 'fldChar') {
            const type = attr(child, 'fldCharType');
            if (type === 'begin') stack.push({ toc: false, instr: '', phase: 'instr' });
            else if (type === 'separate') {
              const top = stack[stack.length - 1];
              if (top) {
                top.phase = 'result';
                top.toc = /^\s*TOC\b/i.test(top.instr);
                if (top.toc) this.hasToc = true;
                const ref = /^\s*PAGEREF\s+(\S+)/i.exec(top.instr);
                if (ref && tocActive()) pageref.push({ target: ref[1], nodes: [], open: true });
              }
            } else if (type === 'end') {
              const top = stack.pop();
              if (top && /^\s*PAGEREF\b/i.test(top.instr)) {
                const open = [...pageref].reverse().find((p) => p.open);
                if (open) open.open = false;
              }
            }
            continue;
          }
          if (name === 'instrText') {
            const top = stack[stack.length - 1];
            if (top && top.phase === 'instr') top.instr += child.textContent ?? '';
            continue;
          }
          if (name === 'tab' && local(el) === 'r' && tocActive()) {
            lastTabAt = texts.length;
            continue;
          }
          if (name === 't') {
            if (tocActive()) {
              hasResult = true;
              texts.push(child);
              const open = [...pageref].reverse().find((p) => p.open);
              if (open) open.nodes.push(child);
            }
            continue;
          }
          if (name === 'hyperlink' && anchor === null) anchor = attr(child, 'anchor');
          walk(child);
        }
      };
      walk(paragraph);
      if (!hasResult) continue;
      const last = pageref.length ? pageref[pageref.length - 1] : null;
      let pageNodes: Element[] = [];
      if (last && last.nodes.length > 0) pageNodes = last.nodes;
      else if (lastTabAt >= 0) pageNodes = texts.slice(lastTabAt);
      const label = (nodes: Element[]): string => nodes.map((n) => n.textContent ?? '').join('').trim();
      const cut = last && last.nodes.length > 0 ? texts.indexOf(last.nodes[0]) : lastTabAt >= 0 ? lastTabAt : texts.length;
      this.entries.push({
        paragraph,
        anchor: anchor ?? last?.target ?? null,
        text: texts.slice(0, Math.max(0, cut)).map((n) => n.textContent ?? '').join('').trim(),
        pageNodes,
        written: label(pageNodes),
      });
    }
  }

  setLabel(entry: EntryRef, label: string): void {
    const [first, ...rest] = entry.pageNodes;
    if (!first) return;
    first.textContent = label;
    for (const node of rest) node.textContent = '';
    entry.written = label;
  }

  /** Writes a bookmark at the start of every section; returns the sections in order. */
  addSectionMarkers(): SectionInfo[] {
    const body = this.dom.getElementsByTagNameNS(W_NS, 'body')[0];
    const sections: SectionInfo[] = [];
    if (!body) return sections;
    let maxId = 0;
    for (const b of Array.from(this.dom.getElementsByTagNameNS(W_NS, 'bookmarkStart'))) maxId = Math.max(maxId, Number(attr(b, 'id')) || 0);
    let current: SectionInfo = { type: 'nextPage', marker: null };
    sections.push(current);
    for (const paragraph of Array.from(this.dom.getElementsByTagNameNS(W_NS, 'p'))) {
      if (!current.marker) {
        maxId += 1;
        const name = `astra_sec_${sections.length}`;
        const start = this.dom.createElementNS(W_NS, 'w:bookmarkStart');
        start.setAttributeNS(W_NS, 'w:id', String(maxId));
        start.setAttributeNS(W_NS, 'w:name', name);
        const end = this.dom.createElementNS(W_NS, 'w:bookmarkEnd');
        end.setAttributeNS(W_NS, 'w:id', String(maxId));
        const pPr = kids(paragraph).find((c) => local(c) === 'pPr');
        const before = pPr ? pPr.nextSibling : paragraph.firstChild;
        paragraph.insertBefore(start, before);
        paragraph.insertBefore(end, start.nextSibling);
        current.marker = name;
      }
      const pPr = kids(paragraph).find((c) => local(c) === 'pPr');
      const sectPr = pPr ? kids(pPr).find((c) => local(c) === 'sectPr') : undefined;
      if (sectPr) {
        Object.assign(current, sectionProperties(sectPr));
        current = { type: 'nextPage', marker: null };
        sections.push(current);
      }
    }
    const last = kids(body).find((c) => local(c) === 'sectPr');
    if (last) Object.assign(current, sectionProperties(last));
    return sections.filter((s, index) => s.marker !== null || index < sections.length - 1);
  }

  toBuffer(): Buffer {
    this.zip.updateFile(this.partName, Buffer.from(new XMLSerializer().serializeToString(this.dom as never), 'utf8'));
    return this.zip.toBuffer();
  }
}

export interface SectionInfo {
  type: string;
  marker: string | null;
  start?: number;
  format?: string;
}

function sectionProperties(sectPr: Element): Partial<SectionInfo> {
  const out: Partial<SectionInfo> = {};
  for (const child of kids(sectPr)) {
    const name = local(child);
    if (name === 'type') out.type = attr(child, 'val') ?? 'nextPage';
    if (name === 'pgNumType') {
      const start = attr(child, 'start');
      if (start !== null && /^-?\d+$/.test(start)) out.start = Number(start);
      const fmt = attr(child, 'fmt');
      if (fmt) out.format = fmt;
    }
  }
  return out;
}

// ---- Printed page numbers --------------------------------------------------------------------------------------

function roman(n: number, upper: boolean): string {
  const table: Array<[number, string]> = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
  let rest = n;
  let out = '';
  for (const [value, text] of table) while (rest >= value) { out += text; rest -= value; }
  return upper ? out.toUpperCase() : out;
}

/** Word's letter numbering: a to z, then aa, bb, cc (the letter repeated). */
function letters(n: number, upper: boolean): string {
  const letter = String.fromCharCode(97 + ((n - 1) % 26));
  const text = letter.repeat(Math.floor((n - 1) / 26) + 1);
  return upper ? text.toUpperCase() : text;
}

/** The text of a page number in a numbering format, or `null` for a format that is not supported. */
export function formatPageNumber(n: number, format: string | undefined): string | null {
  const f = format ?? 'decimal';
  if (f === 'decimal') return String(n);
  if (n < 1) return null;
  if (f === 'upperRoman') return roman(n, true);
  if (f === 'lowerRoman') return roman(n, false);
  if (f === 'upperLetter') return letters(n, true);
  if (f === 'lowerLetter') return letters(n, false);
  return null;
}

interface Numbering {
  page: number;
  base: number;
  format: string | undefined;
}

/**
 * The printed page number of a physical page, from the page each section starts on and the section's numbering.
 * Returns `{ label }` or `{ problem }` when the numbering cannot be worked out.
 */
export function printedPageLabel(sections: SectionInfo[], startPages: Map<string, number>, page: number): { label: string } | { problem: string } {
  const table: Numbering[] = [];
  let previous: Numbering | null = null;
  for (const section of sections) {
    const at = section.marker ? startPages.get(section.marker) : undefined;
    if (at === undefined) {
      if (section.marker) return { problem: 'the page a section starts on could not be read from the layout' };
      continue;
    }
    if (previous && at < previous.page) return { problem: 'the sections are not in page order in the layout' };
    if (previous && at === previous.page) {
      // A continuous section starts in the middle of a page: its numbering cannot be told for that page.
      if (section.start !== undefined || (section.format ?? 'decimal') !== (previous.format ?? 'decimal')) {
        return { problem: 'page numbering changes in the middle of a page (continuous section break)' };
      }
      continue;
    }
    const carried = previous ? previous.base + (at - 1 - previous.page) + 1 : 1;
    // A section without a numbering format is numbered in decimal, whatever the section before it used.
    const entry: Numbering = { page: at, base: section.start ?? carried, format: section.format };
    table.push(entry);
    previous = entry;
  }
  let hit: Numbering | undefined;
  for (const entry of table) if (entry.page <= page) hit = entry;
  if (!hit) return { problem: 'the page is before the first section' };
  const text = formatPageNumber(hit.base + (page - hit.page), hit.format);
  return text === null ? { problem: `the page number format "${hit.format}" is not supported` } : { label: text };
}

// ---- The check -----------------------------------------------------------------------------------------------

/** Draws the document and returns the PDF. With `destinations`, bookmarks are written as named destinations. */
export type TocRenderFunction = (docx: Buffer, options: { destinations: boolean }) => Promise<Buffer>;

export interface TocCheckOptions {
  /** The most times the document is drawn. The default is 3. */
  maxRenders?: number;
  /** @internal Tests only: replaces the reader of the layout (page of each bookmark, or null when it cannot be read). */
  readLayout?: (pdf: Buffer, names: string[]) => Map<string, number> | null;
}

export interface TocCheckResult {
  pdf: Buffer;
  toc: TocReport;
}

/** Whether a document has a table of contents (a field `TOC`). */
export function hasTableOfContents(docx: Buffer): boolean {
  try {
    return new TocDocument(docx).hasToc;
  } catch {
    return false;
  }
}

export const DEFAULT_TOC_RENDERS = 3;

function defaultLayoutReader(pdf: Buffer, names: string[]): Map<string, number> | null {
  const dests = readNamedDestinations(pdf);
  if (!dests) return null;
  const out = new Map<string, number>();
  for (const name of names) {
    const page = destinationPage(dests, name);
    if (page !== undefined) out.set(name, page);
  }
  return out;
}

/**
 * Draws a document with LibreOffice and makes the page numbers of its table of contents the pages its headings are on.
 * A document with no table of contents is drawn once, as it is. Otherwise the numbers are read from the layout, written
 * into the temporary copy, and the copy is drawn again until a draw shows the numbers it holds (at most `maxRenders`).
 * The PDF returned is the last one drawn.
 */
export async function renderWithTocCheck(docx: Buffer, render: TocRenderFunction, options: TocCheckOptions = {}): Promise<TocCheckResult> {
  let toc: TocDocument;
  try {
    toc = new TocDocument(docx);
  } catch {
    return { pdf: await render(docx, { destinations: false }), toc: { status: 'none' } };
  }
  if (!toc.hasToc) return { pdf: await render(docx, { destinations: false }), toc: { status: 'none' } };

  const maxRenders = Math.max(1, options.maxRenders ?? DEFAULT_TOC_RENDERS);
  const read = options.readLayout ?? defaultLayoutReader;
  const sections = toc.addSectionMarkers();
  const anchors = [...new Set(toc.entries.map((e) => e.anchor).filter((a): a is string => !!a))];
  const names = [...anchors, ...sections.map((s) => s.marker).filter((m): m is string => !!m)];
  const unreadable = toc.unreadable.map((problem) => ({ entry: '(table of contents)', problem }));
  if (toc.entries.length === 0) {
    return { pdf: await render(toc.toBuffer(), { destinations: false }), toc: { status: 'unverified', reason: 'no entry of the table of contents could be read', entries: unreadable, renders: 1 } };
  }

  let pdf: Buffer = Buffer.alloc(0);
  let renders = 0;
  let issues: TocEntryIssue[] = [];
  for (;;) {
    pdf = await render(toc.toBuffer(), { destinations: true });
    renders += 1;
    const layout = read(pdf, names);
    if (!layout) {
      return { pdf, toc: { status: 'unverified', reason: 'the page layout could not be read from the rendered PDF', renders } };
    }
    const startPages = new Map<string, number>();
    for (const s of sections) if (s.marker && layout.has(s.marker)) startPages.set(s.marker, layout.get(s.marker) as number);
    issues = [...unreadable];
    const changed: Array<{ entry: EntryRef; label: string }> = [];
    for (const entry of toc.entries) {
      if (!entry.anchor) {
        issues.push({ entry: entry.text, written: entry.written, problem: 'the entry has no link to a heading, so its page cannot be looked up' });
        continue;
      }
      if (entry.pageNodes.length === 0) {
        issues.push({ entry: entry.text, problem: 'the entry has no page number' });
        continue;
      }
      const page = layout.get(entry.anchor);
      if (page === undefined) {
        issues.push({ entry: entry.text, written: entry.written, problem: `the heading (bookmark ${entry.anchor}) was not found in the layout` });
        continue;
      }
      const printed = printedPageLabel(sections, startPages, page);
      if ('problem' in printed) {
        issues.push({ entry: entry.text, written: entry.written, problem: printed.problem });
        continue;
      }
      if (printed.label !== entry.written) changed.push({ entry, label: printed.label });
    }
    if (changed.length === 0) break;
    if (renders >= maxRenders) {
      const moving = changed.map(({ entry, label }) => ({ entry: entry.text, written: entry.written, actual: label, problem: 'the page of the heading kept changing when the numbers were written' }));
      return { pdf, toc: { status: 'unverified', reason: `the page numbers did not settle in ${renders} renders`, entries: [...issues, ...moving], renders } };
    }
    for (const { entry, label } of changed) toc.setLabel(entry, label);
  }
  if (issues.length > 0) {
    return { pdf, toc: { status: 'unverified', reason: `${issues.length} entr${issues.length === 1 ? 'y' : 'ies'} could not be checked`, entries: issues, renders } };
  }
  return { pdf, toc: { status: 'verified', renders } };
}

const MAX_LISTED_ENTRIES = 10;

/**
 * Plain sentences about a table-of-contents report, for a CLI or a tool to show: a warning for `unverified`, a note
 * for `not-checked`, nothing for `verified` and `none`. The first line is the headline; the others name the entries.
 */
export function tocNotes(toc: TocReport | undefined): string[] {
  if (!toc) return [];
  if (toc.status === 'not-checked') {
    return ["table of contents: Word drew this file and calculates its own page numbers; ASTra did not check them (render with LibreOffice to have them checked)"];
  }
  if (toc.status !== 'unverified') return [];
  const lines = [`table of contents: the page numbers are NOT verified${toc.reason ? ` (${toc.reason})` : ''}`];
  const entries = toc.entries ?? [];
  for (const e of entries.slice(0, MAX_LISTED_ENTRIES)) {
    const numbers = [e.written !== undefined ? `written ${e.written}` : '', e.actual !== undefined ? `page ${e.actual}` : ''].filter(Boolean).join(', ');
    lines.push(`  "${e.entry}": ${e.problem}${numbers ? ` (${numbers})` : ''}`);
  }
  if (entries.length > MAX_LISTED_ENTRIES) lines.push(`  ... and ${entries.length - MAX_LISTED_ENTRIES} more`);
  return lines;
}
