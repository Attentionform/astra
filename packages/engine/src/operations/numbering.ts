// Numbers and cross-references as real Word fields: `SEQ` numbers things, `REF` and `NOTEREF` cite them, and this module keeps the text that
// those fields show up to date, so a viewer that does not compute fields shows the same numbers as Word.
import { characterInTree } from '../ooxml/paragraph-text';
import { paragraphOutlineLevel } from '../ooxml/heading-level';
import type { NumberingMap, StylesMap } from '../ast';
import { listLabels } from './list-labels';
import { createWordElement } from '../ooxml/ns';
import { toError } from '../errors';

/** What can be cited, and the short code that its hidden bookmark carries. */
export type ReferenceKind = 'eq' | 'fig' | 'tab' | 'sec' | 'fn' | 'page';

const LABEL = /^[A-Za-z0-9_:-]{1,30}$/;

/** The hidden bookmark of a label: `_Ref_eq_softmax`. Word keeps only letters, digits and `_`, so `-` and `:` become `_`. */
export function bookmarkNameOf(kind: ReferenceKind, label: string): string {
  if (!LABEL.test(label)) {
    throw toError('E_VALIDATION', `the label '${String(label).slice(0, 60)}' is not one that can be cited`, 'use 1 to 30 letters, digits, _, - or :, without the kind (softmax, not eq:softmax).');
  }
  return `_Ref_${kind}_${label.replace(/[-:]/g, '_')}`;
}

function element(doc: Document, tag: string, attributes: Record<string, string> = {}): Element {
  const el = createWordElement(doc, tag);
  for (const [name, value] of Object.entries(attributes)) el.setAttribute(name, value);
  return el;
}

function run(doc: Document, child: Element, rPr?: Element): Element {
  const r = createWordElement(doc, 'w:r');
  if (rPr) r.appendChild(rPr.cloneNode(true));
  r.appendChild(child);
  return r;
}

function textElement(doc: Document, tag: 'w:t' | 'w:instrText', text: string): Element {
  const t = element(doc, tag, { 'xml:space': 'preserve' });
  t.appendChild(doc.createTextNode(text));
  return t;
}

/** A field with its shown text: begin, instruction, separate, result, end. */
export function fieldRuns(doc: Document, instruction: string, result: string, rPr?: Element): Element[] {
  return [
    run(doc, element(doc, 'w:fldChar', { 'w:fldCharType': 'begin' }), rPr),
    run(doc, textElement(doc, 'w:instrText', ` ${instruction} `), rPr),
    run(doc, element(doc, 'w:fldChar', { 'w:fldCharType': 'separate' }), rPr),
    run(doc, textElement(doc, 'w:t', result), rPr),
    run(doc, element(doc, 'w:fldChar', { 'w:fldCharType': 'end' }), rPr),
  ];
}

/** A field of the document, in the order it starts. */
export interface Field {
  instruction: string;
  /** The paragraph that the field starts in. */
  paragraph: Element | null;
  begin: Element;
  /** The elements that hold the shown text, and the one of the separator (or the simple field) they follow. */
  texts: Element[];
  separator: Element | null;
}

function ancestor(el: Node | null, tags: readonly string[]): Element | null {
  for (let n = el?.parentNode ?? null; n; n = n.parentNode) if (tags.includes((n as Element).tagName)) return n as Element;
  return null;
}

/** Whether a tracked change that is pending removes the element: numbers follow the document with every change accepted. */
function isDeleted(el: Element): boolean {
  if (ancestor(el, ['w:del', 'w:moveFrom'])) return true;
  const row = ancestor(el, ['w:tr']);
  const trPr = row?.getElementsByTagName('w:trPr')[0];
  return !!trPr && trPr.parentNode === row && trPr.getElementsByTagName('w:del').length > 0;
}

/** Every field under `root`, complex and simple, in document order. */
export function fieldsIn(root: Element): Field[] {
  const fields: Field[] = [];
  const open: (Field & { inResult: boolean })[] = [];
  const all = root.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const el = all[i] as Element;
    const tag = el.tagName;
    if (tag === 'w:fldChar') {
      const type = el.getAttribute('w:fldCharType');
      if (type === 'begin') {
        const field = { instruction: '', paragraph: ancestor(el, ['w:p']), begin: el, texts: [] as Element[], separator: null as Element | null, inResult: false };
        open.push(field);
        fields.push(field);
      } else if (type === 'separate' && open.length > 0) {
        open[open.length - 1].inResult = true;
        open[open.length - 1].separator = el;
      } else if (type === 'end') {
        open.pop();
      }
    } else if (tag === 'w:instrText' && open.length > 0 && !open[open.length - 1].inResult) {
      open[open.length - 1].instruction += el.textContent ?? '';
    } else if (tag === 'w:t' && open.length > 0 && open[open.length - 1].inResult) {
      open[open.length - 1].texts.push(el);
    } else if (tag === 'w:fldSimple') {
      fields.push({ instruction: el.getAttribute('w:instr') ?? '', paragraph: ancestor(el, ['w:p']), begin: el, texts: Array.from(el.getElementsByTagName('w:t')), separator: el });
    }
  }
  return fields;
}

/** Writes the shown text of a field. Returns whether anything changed. */
function show(field: Field, value: string): boolean {
  if (field.texts.map((t) => t.textContent ?? '').join('') === value) return false;
  let [first] = field.texts;
  if (!first) {
    const doc = field.begin.ownerDocument as Document;
    first = textElement(doc, 'w:t', '');
    if (field.begin.tagName === 'w:fldSimple') field.begin.appendChild(run(doc, first));
    else {
      const after = field.separator?.parentNode as Element | null | undefined;
      if (!after) return false;
      after.parentNode?.insertBefore(run(doc, first), after.nextSibling);
    }
  }
  while (first.firstChild) first.removeChild(first.firstChild);
  first.appendChild((first.ownerDocument as Document).createTextNode(value));
  first.setAttribute('xml:space', 'preserve');
  for (const other of field.texts.slice(1)) other.parentNode?.removeChild(other);
  return true;
}

/** The words of an instruction, and its switches with what follows each. */
function parse(instruction: string): { words: string[]; switches: Map<string, string | undefined> } {
  const parts = instruction.match(/"[^"]*"|\S+/g) ?? [];
  const words: string[] = [];
  const switches = new Map<string, string | undefined>();
  for (let i = 0; i < parts.length; i++) {
    if (parts[i].startsWith('\\')) {
      const name = parts[i].slice(1).toLowerCase();
      // Only these switches of the fields kept here take a value.
      // `\s` takes a level in `SEQ`; `STYLEREF` writes it with nothing after it.
      const takes = name === '*' || name === '#' || ((name === 'r' || name === 's') && /^\d+$/.test(parts[i + 1] ?? ''));
      const value = takes ? parts[++i] : undefined;
      // `\* MERGEFORMAT` keeps the look; it must not hide `\* ROMAN` before it.
      if (!(name === '*' && /^mergeformat$/i.test(value ?? ''))) switches.set(name, value);
    } else words.push(parts[i].replace(/^"|"$/g, ''));
  }
  return { words, switches };
}

function roman(n: number): string {
  let rest = n;
  let out = '';
  for (const [value, letters] of [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']] as const) {
    while (rest >= value) { out += letters; rest -= value; }
  }
  return out;
}

function formatted(n: number, format: string | undefined): string {
  if (!format) return String(n);
  if (/^roman$/i.test(format)) return format.startsWith('r') ? roman(n).toLowerCase() : roman(n);
  if (/^alphabetic$/i.test(format)) {
    const letter = String.fromCharCode((format.startsWith('a') ? 97 : 65) + ((n - 1) % 26));
    return letter.repeat(Math.floor((n - 1) / 26) + 1);
  }
  return String(n);
}

/**
 * The text between a bookmark's start and its end, as it stands with every change accepted. Null when the bookmark is not there, or covers
 * more than one paragraph: what a reference to such a passage shows is left to Word.
 */
function bookmarkText(root: Element, name: string, values: Map<Element, string>): string | null {
  let id: string | null = null;
  let text = '';
  const all = root.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const el = all[i] as Element;
    if (id === null) {
      if (el.tagName === 'w:bookmarkStart' && el.getAttribute('w:name')?.toLowerCase() === name.toLowerCase()) id = el.getAttribute('w:id');
    } else if (el.tagName === 'w:bookmarkEnd' && el.getAttribute('w:id') === id) {
      return text;
    } else if (el.tagName === 'w:p' && text !== '') {
      return null;
    } else if (el.tagName !== 'w:instrText' && !isDeleted(el)) {
      // The text of a field counts as it will read, not as it was last written.
      text += values.get(el) ?? characterInTree(el) ?? '';
    }
  }
  return null;
}

/** The number of the footnote whose mark a bookmark encloses, counting the marks that take a number, in document order. */
function footnoteNumber(root: Element, name: string): number | string | null {
  let id: string | null = null;
  // The footnotes of a document can start at another number than 1.
  const given = Array.from(root.getElementsByTagName('w:footnotePr'))[0]?.getElementsByTagName('w:numStart')[0]?.getAttribute('w:val');
  let count = given ? Number(given) - 1 : 0;
  const all = root.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const el = all[i] as Element;
    if (el.tagName === 'w:bookmarkStart' && el.getAttribute('w:name')?.toLowerCase() === name.toLowerCase()) id = el.getAttribute('w:id');
    else if (el.tagName === 'w:footnoteReference' && !el.getAttribute('w:customMarkFollows') && !isDeleted(el)) {
      count++;
      if (id !== null) return count;
    } else if (el.tagName === 'w:footnoteReference' && !isDeleted(el) && id !== null) {
      // A mark of the author's own stands beside the reference, and a citation shows it.
      return (el.parentNode as Element).getElementsByTagName('w:t')[0]?.textContent ?? null;
    } else if (id !== null && el.tagName === 'w:bookmarkEnd' && el.getAttribute('w:id') === id) return null;
  }
  return null;
}

/** The children of one element that make up a field, from the run of its beginning to the run of its end. */
export function fieldSpan(field: Field): Element[] {
  if (field.begin.tagName === 'w:fldSimple') return [field.begin];
  let first = field.begin.parentNode as Element;
  if (['w:ins', 'w:moveTo'].includes((first.parentNode as Element).tagName)) first = first.parentNode as Element;
  const span: Element[] = [];
  let depth = 0;
  for (let child: Node | null = first; child; child = child.nextSibling) {
    if (child.nodeType !== 1) continue;
    const element = child as Element;
    span.push(element);
    for (const mark of Array.from(element.getElementsByTagName('w:fldChar'))) {
      const type = mark.getAttribute('w:fldCharType');
      if (type === 'begin') depth++;
      else if (type === 'end' && --depth === 0) return span;
    }
  }
  return [];
}

/** The live references whose target is gone: removed, or deleted by a tracked change. Only the hidden `_Ref` bookmarks of cross-references count. */
export function brokenReferences(body: Element): { field: Field; target: string }[] {
  const starts = new Map(Array.from(body.getElementsByTagName('w:bookmarkStart')).map((b) => [(b.getAttribute('w:name') ?? '').toLowerCase(), b]));
  const gone = (name: string): boolean => {
    const start = starts.get(name.toLowerCase());
    if (!start || isDeleted(start)) return true;
    const paragraph = ancestor(start, ['w:p']);
    const mark = paragraph?.getElementsByTagName('w:pPr')[0]?.getElementsByTagName('w:rPr')[0];
    return !!mark?.getElementsByTagName('w:del').length && !bookmarkText(body, name, new Map());
  };
  return fieldsIn(body).flatMap((field) => {
    const [type, target] = field.instruction.trim().split(/\s+/);
    const cites = ['REF', 'PAGEREF', 'NOTEREF'].includes(type?.toUpperCase() ?? '') && target?.toLowerCase().startsWith('_ref');
    return cites && !isDeleted(field.begin) && gone(target) ? [{ field, target }] : [];
  });
}

/** Removes a reference: `convert-to-text` leaves the shown text as plain runs, `remove` leaves nothing. With `track`, as tracked changes. */
export function unlinkReference(field: Field, mode: 'convert-to-text' | 'remove', track?: { author: string; date: string; next: () => number }): void {
  const span = fieldSpan(field);
  if (span.length === 0) return;
  const parent = span[0].parentNode as Element;
  const doc = parent.ownerDocument as Document;
  const keeps = (run: Element): boolean => mode === 'convert-to-text' && (field.begin.tagName === 'w:fldSimple' || field.texts.some((t) => t.parentNode === run));
  // A simple field holds its runs; a complex one is a run of siblings.
  const runs = field.begin.tagName === 'w:fldSimple' ? Array.from(field.begin.childNodes).filter((c) => c.nodeType === 1) as Element[] : span;
  if (field.begin.tagName === 'w:fldSimple') {
    for (const run of runs) parent.insertBefore(run, field.begin);
    parent.removeChild(field.begin);
  }
  let mark: Element | null = null;
  for (const run of runs) {
    if (keeps(run)) { mark = null; continue; }
    if (!track) { parent.removeChild(run); continue; }
    if (!mark) {
      mark = element(doc, 'w:del', { 'w:id': String(track.next()), 'w:author': track.author, 'w:date': track.date });
      parent.insertBefore(mark, run);
    }
    mark.appendChild(run);
    for (const [from, to] of [['w:t', 'w:delText'], ['w:instrText', 'w:delInstrText']]) {
      for (const old of Array.from(run.getElementsByTagName(from))) {
        const replacement = textElement(doc, 'w:t', old.textContent ?? '');
        const renamed = element(doc, to, { 'xml:space': 'preserve' });
        while (replacement.firstChild) renamed.appendChild(replacement.firstChild);
        run.replaceChild(renamed, old);
      }
    }
  }
}

/** What the numbers of a document depend on besides its body. */
export interface NumberingContext {
  styles?: StylesMap;
  numbering?: NumberingMap;
}

/** The paragraph that a bookmark starts in, or before. */
function bookmarkParagraph(body: Element, name: string): Element | null {
  const start = Array.from(body.getElementsByTagName('w:bookmarkStart')).find((b) => b.getAttribute('w:name')?.toLowerCase() === name.toLowerCase());
  if (!start) return null;
  return ancestor(start, ['w:p']) ?? (start.nextSibling as Element | null);
}

/** What each `SEQ`, `REF` and `NOTEREF` field of the body should show. A field that needs more than the text (a `REF` with a number switch) is left out. */
function computeFields(body: Element, { styles, numbering }: NumberingContext): { field: Field; value: string }[] {
  const out: { field: Field; value: string }[] = [];
  const fields = fieldsIn(body).filter((field) => !isDeleted(field.begin));
  if (fields.length === 0) return out;
  const values = new Map<Element, string>();
  const give = (field: Field, value: string): void => {
    out.push({ field, value });
    field.texts.forEach((t, i) => values.set(t, i === 0 ? value : ''));
  };

  // Sequences first: what cites them reads their new text.
  const headings: number[] = [];
  const place = new Map<Element, number>();
  const paragraphs = body.getElementsByTagName('w:p');
  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs[i] as Element;
    place.set(p, i);
    headings.push(paragraphOutlineLevel(p, styles) ?? 0);
  }
  const counts = new Map<string, { value: number; at: number }>();
  for (const field of fields) {
    const { words, switches } = parse(field.instruction);
    if (words[0]?.toUpperCase() !== 'SEQ' || !words[1]) continue;
    const name = words[1].toLowerCase();
    const at = (field.paragraph && place.get(field.paragraph)) ?? 0;
    const last = counts.get(name) ?? { value: 0, at: -1 };
    let value = last.value;
    const level = Number(switches.get('s'));
    // `\s n` starts again after each heading of level n or above.
    if (level > 0 && headings.slice(last.at + 1, at + 1).some((h) => h > 0 && h <= level)) value = 0;
    if (switches.has('r')) value = Number(switches.get('r')) || 0;
    else if (!switches.has('c')) value += 1;
    counts.set(name, { value, at });
    if (!switches.has('h')) give(field, formatted(value, switches.get('*')));
  }

  let labels: Map<Element, string> | undefined;
  // The number of the heading that a field stands under (`STYLEREF 1 \n`, or `\s` as Word writes it in captions), before the references that repeat it.
  for (const field of fields) {
    const { words, switches } = parse(field.instruction);
    if (words[0]?.toUpperCase() !== 'STYLEREF' || words[1] !== '1' || !(switches.has('n') || switches.has('s')) || !field.paragraph) continue;
    labels ??= listLabels(body, numbering, styles);
    for (let i = place.get(field.paragraph) ?? 0; i >= 0; i--) {
      if (headings[i] !== 1) continue;
      const label = labels.get(paragraphs[i] as Element);
      if (label) give(field, label);
      break;
    }
  }
  for (const field of fields) {
    const { words, switches } = parse(field.instruction);
    const type = words[0]?.toUpperCase();
    if (!words[1]) continue;
    if (type === 'REF' && switches.has('r')) {
      // The number of the paragraph that holds the bookmark. A paragraph without one keeps the shown text.
      labels ??= listLabels(body, numbering, styles);
      const paragraph = bookmarkParagraph(body, words[1]);
      const label = paragraph && labels.get(paragraph);
      if (label) give(field, label);
    } else if (type === 'REF' && !['n', 'w', 'p', 't', 'd', 'f'].some((s) => switches.has(s))) {
      const text = bookmarkText(body, words[1], values);
      if (text !== null) give(field, text);
    } else if (type === 'NOTEREF') {
      const number = footnoteNumber(body, words[1]);
      if (number !== null) give(field, String(number));
    }
  }
  return out;
}

/** What the numbering fields should show now, by field. Taken before an edit and handed to `renumberFields` after it. */
export function fieldValues(body: Element, context: NumberingContext = {}): Map<Element, string> {
  return new Map(computeFields(body, context).map(({ field, value }) => [field.begin, value]));
}

/** A field whose shown number changed. */
export interface NumberChange {
  paragraph: Element;
  from: string;
  to: string;
}

/**
 * A reference to a section shows its number where the heading has one and its text where it has none. Numbering the headings, or taking
 * their numbers away, after the reference was made switches it over, so the order of the two steps does not matter.
 */
function followHeadingNumbers(body: Element, { styles, numbering }: NumberingContext): void {
  let labels: Map<Element, string> | undefined;
  for (const field of fieldsIn(body)) {
    const { words, switches } = parse(field.instruction);
    const target = words[1] ?? '';
    if (words[0]?.toUpperCase() !== 'REF' || !target.toLowerCase().startsWith('_ref_sec_') || !field.paragraph || isDeleted(field.begin)) continue;
    if (['n', 'w', 'p', 't', 'd', 'f'].some((name) => switches.has(name))) continue;
    const heading = bookmarkParagraph(body, target);
    if (!heading) continue;
    labels ??= listLabels(body, numbering, styles);
    if (labels.has(heading) === switches.has('r')) continue;
    const written = Array.from(field.paragraph.getElementsByTagName('w:instrText')).find((t) => (t.textContent ?? '').trim() === field.instruction.trim());
    if (written) written.textContent = ` REF ${target} ${labels.has(heading) ? '\\r ' : ''}\\h `;
  }
}

/**
 * Writes what the numbering fields should show, without tracked changes. With `before`, only the fields that are new or whose value the edit
 * changed are written, so numbers that were already out of date in an opened file stay as they are.
 */
export function renumberFields(body: Element, context: NumberingContext = {}, before?: Map<Element, string>): NumberChange[] {
  const changes: NumberChange[] = [];
  followHeadingNumbers(body, context);
  for (const { field, value } of computeFields(body, context)) {
    if (before && before.get(field.begin) === value) continue;
    const from = field.texts.map((t) => t.textContent ?? '').join('');
    if (show(field, value) && field.paragraph) changes.push({ paragraph: field.paragraph, from, to: value });
  }
  return changes;
}
