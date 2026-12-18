// A numbered equation: a borderless one-row table with the formula in the middle and its number at one side. Word breaks a long formula inside
// its cell and keeps the number level with it, and LibreOffice shows the number too; a tab stop or Word's own `#` form does neither.
import { createWordElement } from '../ooxml/ns';
import { allocateNextBookmarkId } from '../manipulators/relationships';
import { appendRunText } from '../ooxml/paragraph-text';
import { bookmarkNameOf, fieldRuns } from './numbering';
import { toError } from '../errors';
import { formatParts, type NumberingSettings } from './numbering-settings';

const NUMBER_WIDTH = 900;

export function isEquationTable(el: Element): boolean {
  return el.tagName === 'w:tbl' && numberParagraphs(el).length > 0 && el.getElementsByTagName('m:oMath').length > 0;
}

/** Each numbered formula of an equation table: the math, the number as it reads and the labels it is cited by. */
export function equationRows(table: Element): { math: Element; number: string; typed: boolean; labels: string[] }[] {
  return Array.from(table.getElementsByTagName('w:tr')).flatMap((row) => {
    const math = row.getElementsByTagName('m:oMath')[0];
    const paragraph = numberParagraphs(row)[0];
    if (!math || !paragraph) return [];
    const { labels } = numberBookmarks(paragraph);
    const number = Array.from(paragraph.getElementsByTagName('w:t')).map((t) => t.textContent ?? '').join('');
    return [{ math, number, typed: paragraph.getElementsByTagName('w:instrText').length === 0, labels }];
  });
}

/** The number of one row: `auto` takes the next number, `same` repeats it (for the lettered rows); anything else is written as it is (`A.1`). */
export interface EquationNumber {
  number: string;
  labels?: string[];
  part?: 'first' | 'next';
}

function el(doc: Document, tag: string, attributes: Record<string, string> = {}, ...children: Element[]): Element {
  const node = createWordElement(doc, tag);
  for (const [name, value] of Object.entries(attributes)) node.setAttribute(name, value);
  for (const child of children) node.appendChild(child);
  return node;
}

function textRun(doc: Document, text: string): Element {
  const r = createWordElement(doc, 'w:r');
  appendRunText(r, text);
  return r;
}

function paragraph(doc: Document, jc: string | undefined, ...children: Element[]): Element {
  const pPr = el(doc, 'w:pPr', {}, el(doc, 'w:spacing', { 'w:before': '60', 'w:after': '60' }), ...(jc ? [el(doc, 'w:jc', { 'w:val': jc })] : []));
  return el(doc, 'w:p', {}, pPr, ...children);
}

function cell(doc: Document, width: number, content: Element): Element {
  return el(doc, 'w:tc', {}, el(doc, 'w:tcPr', {}, el(doc, 'w:tcW', { 'w:w': String(width), 'w:type': 'dxa' }), el(doc, 'w:vAlign', { 'w:val': 'center' })), content);
}

/** Refuses a label that the document already uses for this kind of thing. */
export function assertNewLabel(body: Element, bookmark: string, label: string): void {
  const wanted = bookmark.toLowerCase();
  if (Array.from(body.getElementsByTagName('w:bookmarkStart')).some((b) => (b.getAttribute('w:name') ?? '').toLowerCase() === wanted)) {
    throw toError('E_VALIDATION', `the label '${label}' is already in use`, 'use another label; labels do not differ by case, and - and : count as _.');
  }
}

/** The bookmark around every number, by which it is found again: `_EqNum1`, `_EqNum2`, ... */
const NUMBER_MARK = '_EqNum';

/** The next free suffix of a number bookmark. The names count within the document, so that the same edits write the same file. */
function nextMarkNumber(doc: Document): number {
  return Array.from(doc.getElementsByTagName('w:bookmarkStart'))
    .reduce((max, b) => Math.max(max, Number(/^_EqNum(\d+)$/.exec(b.getAttribute('w:name') ?? '')?.[1] ?? 0)), 0) + 1;
}

/** Where the ids and the mark names of new numbers come from. */
export interface NumberIds {
  bookmark: () => number;
  mark: () => string;
}

function freshIds(doc: Document): NumberIds {
  let id = allocateNextBookmarkId(doc);
  let mark = nextMarkNumber(doc);
  return { bookmark: () => id++, mark: () => `${NUMBER_MARK}${mark++}` };
}

/**
 * The runs of a number as the settings write it, with a bookmark around the number itself and one more for each label.
 * A lettered part (`a`, `b`) follows the number and is outside the bookmarks, so a label cites the whole group.
 */
export function numberContent(doc: Document, { number, labels, part }: EquationNumber, settings: NumberingSettings, ids: NumberIds = freshIds(doc)): Element[] {
  const { open, separator, close } = formatParts(settings.equationFormat);
  const inner: Element[] = [];
  if (number === 'auto' || number === 'same') {
    const level = settings.restart === 'none' ? (separator === undefined ? 0 : 1) : Number(settings.restart.slice(-1));
    if (separator !== undefined) inner.push(...fieldRuns(doc, 'STYLEREF 1 \\n', '0'), textRun(doc, separator));
    inner.push(...fieldRuns(doc, `SEQ Equation \\* ARABIC${level > 0 ? ` \\s ${level}` : ''}${number === 'same' ? ' \\c' : ''}`, '0'));
  } else {
    inner.push(textRun(doc, number));
  }
  const bookmarks = [{ id: ids.bookmark(), name: ids.mark() }, ...(labels ?? []).map((label) => ({ id: ids.bookmark(), name: bookmarkNameOf('eq', label) }))];
  const starts = bookmarks.map(({ id, name }) => el(doc, 'w:bookmarkStart', { 'w:id': String(id), 'w:name': name }));
  const ends = bookmarks.map(({ id }) => el(doc, 'w:bookmarkEnd', { 'w:id': String(id) }));
  const letter = part === undefined ? [] : fieldRuns(doc, `SEQ EquationPart \\* alphabetic${part === 'first' ? ' \\r 1' : ''}`, 'a');
  return [...(open ? [textRun(doc, open)] : []), ...starts, ...inner, ...ends, ...letter, ...(close ? [textRun(doc, close)] : [])];
}

/** The paragraphs of a document that hold an equation number. */
export function numberParagraphs(body: Element): Element[] {
  return Array.from(body.getElementsByTagName('w:bookmarkStart'))
    .filter((b) => b.getAttribute('w:name')?.startsWith(NUMBER_MARK))
    .flatMap((b) => ((b.parentNode as Element).tagName === 'w:p' ? [b.parentNode as Element] : []));
}

/** The bookmarks of a number paragraph: the one around the number, and its labels. */
export function numberBookmarks(paragraph: Element): { mark?: Element; labels: string[] } {
  const starts = Array.from(paragraph.getElementsByTagName('w:bookmarkStart'));
  return {
    mark: starts.find((b) => b.getAttribute('w:name')?.startsWith(NUMBER_MARK)),
    labels: starts.flatMap((b) => /^_Ref_eq_(.*)$/.exec(b.getAttribute('w:name') ?? '')?.[1] ?? []),
  };
}

/** Writes every equation number again in the format the settings now give. A typed number (`A.1`) keeps its text. */
export function rewriteNumbers(body: Element, settings: NumberingSettings): void {
  const ids = freshIds(body.ownerDocument as Document);
  for (const paragraph of numberParagraphs(body)) {
    const doc = paragraph.ownerDocument as Document;
    const { mark, labels } = numberBookmarks(paragraph);
    const instructions = Array.from(paragraph.getElementsByTagName('w:instrText')).map((t) => t.textContent ?? '');
    const sequence = instructions.find((t) => /SEQ Equation\s/.test(`${t} `));
    const letter = instructions.find((t) => t.includes('SEQ EquationPart'));
    let typed = '';
    for (let n = mark?.nextSibling; n && !((n as Element).tagName === 'w:bookmarkEnd' && (n as Element).getAttribute('w:id') === mark?.getAttribute('w:id')); n = n.nextSibling) {
      typed += n.textContent ?? '';
    }
    const content = numberContent(doc, {
      number: sequence ? (sequence.includes('\\c') ? 'same' : 'auto') : typed,
      labels,
      ...(letter === undefined ? {} : { part: letter.includes('\\r') ? 'first' as const : 'next' as const }),
    }, settings, { bookmark: ids.bookmark, mark: () => mark?.getAttribute('w:name') ?? ids.mark() });
    for (const child of Array.from(paragraph.childNodes)) if ((child as Element).tagName !== 'w:pPr') paragraph.removeChild(child);
    for (const child of content) paragraph.appendChild(child);
  }
}

/** Makes a numbered equation table as wide as its column: the number cells keep their width and the formula takes the rest. */
export function fitEquationTable(table: Element, textWidth: number): boolean {
  const middle = Math.max(textWidth - 2 * NUMBER_WIDTH, NUMBER_WIDTH);
  const column = table.getElementsByTagName('w:gridCol')[1];
  if (!column || column.getAttribute('w:w') === String(middle)) return false;
  column.setAttribute('w:w', String(middle));
  table.getElementsByTagName('w:tblW')[0]?.setAttribute('w:w', String(middle + 2 * NUMBER_WIDTH));
  for (const row of Array.from(table.getElementsByTagName('w:tr'))) row.getElementsByTagName('w:tcW')[1]?.setAttribute('w:w', String(middle));
  return true;
}

/** The table of one or more formulas (`m:oMathPara` elements), each with its number. */
export function buildEquationTable(doc: Document, rows: { math: Element; numbering: EquationNumber }[], side: 'left' | 'right', textWidth: number, settings: NumberingSettings): Element {
  const middle = Math.max(textWidth - 2 * NUMBER_WIDTH, NUMBER_WIDTH);
  const widths = [NUMBER_WIDTH, middle, NUMBER_WIDTH];
  const none = (edge: string): Element => el(doc, `w:${edge}`, { 'w:val': 'nil' });
  const zero = (edge: string): Element => el(doc, `w:${edge}`, { 'w:w': '0', 'w:type': 'dxa' });
  const table = el(doc, 'w:tbl', {},
    el(doc, 'w:tblPr', {},
      el(doc, 'w:tblW', { 'w:w': String(middle + 2 * NUMBER_WIDTH), 'w:type': 'dxa' }),
      el(doc, 'w:tblBorders', {}, ...['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(none)),
      el(doc, 'w:tblLayout', { 'w:type': 'fixed' }),
      el(doc, 'w:tblCellMar', {}, zero('left'), zero('right'))),
    el(doc, 'w:tblGrid', {}, ...widths.map((w) => el(doc, 'w:gridCol', { 'w:w': String(w) }))));
  // The rows are built apart from the document, so the ids are counted here.
  const ids = freshIds(doc);
  for (const { math, numbering } of rows) {
    const numberParagraph = paragraph(doc, side === 'left' ? 'left' : 'right', ...numberContent(doc, numbering, settings, ids));
    const empty = paragraph(doc, undefined);
    const sides = side === 'left' ? [numberParagraph, empty] : [empty, numberParagraph];
    table.appendChild(el(doc, 'w:tr', {},
      el(doc, 'w:trPr', {}, el(doc, 'w:cantSplit')),
      cell(doc, widths[0], sides[0]),
      cell(doc, widths[1], paragraph(doc, undefined, math)),
      cell(doc, widths[2], sides[1])));
  }
  return table;
}
