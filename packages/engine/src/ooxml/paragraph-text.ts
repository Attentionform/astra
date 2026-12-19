/**
 * The visible text of Word content. Tabs, breaks, hyphens and symbols are characters of that text, so a position
 * means the same thing to every reader and every edit. Pictures, note marks and comment marks are not characters.
 */
import { createWordElement } from './ns';

export const PAGE_BREAK = '\f';
export const COLUMN_BREAK = '\v';
export const NO_BREAK_HYPHEN = '‑';
export const SOFT_HYPHEN = '­';

/** Characters that are written as their own element, never as text inside w:t. */
const SPECIAL = /([\t\n\f\v‑­])/;

/**
 * A footnote or endnote mark that the author chose, such as *: the text beside a reference that takes its own mark, and the same mark
 * at the start of the note. Like a numbered mark it is not a character of the text.
 */
export function isNoteMarkText(child: Element): boolean {
  const run = child.parentNode as Element | null;
  if (run?.tagName !== 'w:r' || (child.tagName !== 'w:t' && child.tagName !== 'w:sym')) return false;
  let styled = false;
  for (let part = run.firstChild as Element | null; part; part = part.nextSibling as Element | null) {
    if ((part.tagName === 'w:footnoteReference' || part.tagName === 'w:endnoteReference') && part.getAttribute('w:customMarkFollows')) return true;
    if (part.tagName === 'w:rPr') {
      const style = (part as Element).getElementsByTagName('w:rStyle')[0]?.getAttribute('w:val');
      styled = style === 'FootnoteReference' || style === 'EndnoteReference';
    }
  }
  if (!styled) return false;
  for (let holder = run.parentNode as Element | null; holder?.tagName; holder = holder.parentNode as Element | null) {
    if (holder.tagName === 'w:footnote' || holder.tagName === 'w:endnote') return true;
  }
  return false;
}

/** What stands beside a formula that is alone in its paragraph: a zero width space, which is no character of the text. */
const FORMULA_ANCHOR = '\u200B';

/**
 * Word shows a formula that is alone in its paragraph as a centred display, whatever the alignment of the paragraph says, unless text
 * stands with it. A formula written in a line, as `\(…\)` in a table cell, gets the anchor, so that it follows its column.
 */
export function anchorLoneFormula(paragraph: Element): void {
  let formulas = 0;
  for (let part = paragraph.firstChild as Element | null; part; part = part.nextSibling as Element | null) {
    if (part.nodeType !== 1 || part.tagName === 'w:pPr' || part.tagName === 'w:bookmarkStart' || part.tagName === 'w:bookmarkEnd') continue;
    if (part.tagName !== 'm:oMath') return;
    formulas += 1;
  }
  if (formulas === 0) return;
  const run = createWordElement(paragraph.ownerDocument as Document, 'w:r');
  const text = createWordElement(paragraph.ownerDocument as Document, 'w:t');
  text.textContent = FORMULA_ANCHOR;
  run.appendChild(text);
  paragraph.appendChild(run);
}

function isFormulaAnchor(child: Element): boolean {
  if (child.tagName !== 'w:t' || child.textContent !== FORMULA_ANCHOR) return false;
  const paragraph = (child.parentNode as Element | null)?.parentNode;
  for (let part = paragraph?.firstChild as Element | null | undefined; part; part = part.nextSibling as Element | null) {
    if (part.tagName === 'm:oMath') return true;
  }
  return false;
}

/** Whether a formula of this paragraph was written in a line, though nothing but the anchor stands with it. */
export function hasFormulaAnchor(paragraph: Element): boolean {
  return Array.from(paragraph.getElementsByTagName('w:t')).some((text) => isFormulaAnchor(text as Element));
}

/** Text in a run that is a sign of the file and not of the reader's text: a note mark of one's own, or the anchor of a formula. */
const isUnreadText = (child: Element): boolean => isNoteMarkText(child) || isFormulaAnchor(child);

/** The characters a child of a run stands for, or null when it is not part of the text. */
export function characterOf(child: Element): string | null {
  if (isUnreadText(child)) return null;
  switch (child.tagName) {
    case 'w:t':
      return child.textContent ?? '';
    case 'w:tab':
      return '\t';
    case 'w:br': {
      const type = child.getAttribute('w:type');
      return type === 'page' ? PAGE_BREAK : type === 'column' ? COLUMN_BREAK : '\n';
    }
    case 'w:cr':
      return '\n';
    case 'w:noBreakHyphen':
      return NO_BREAK_HYPHEN;
    case 'w:softHyphen':
      return SOFT_HYPHEN;
    case 'w:sym': {
      const code = parseInt(child.getAttribute('w:char') ?? '', 16);
      return Number.isInteger(code) && code > 0 && code <= 0xffff ? String.fromCharCode(code) : null;
    }
    default:
      return null;
  }
}

/** The text of one run: its own children only, not the text of a text box it holds. */
export function runText(run: Element): string {
  let text = '';
  for (let child = run.firstChild; child; child = child.nextSibling) {
    if (child.nodeType === 1) text += characterOf(child as Element) ?? '';
  }
  return text;
}

/**
 * Content in a deletion, or at the place a move took it from, is not part of the text. The element names do not
 * always say so: moved text stays w:t, and a deleted tab or break stays w:tab or w:br.
 */
export function isRemoved(el: Element): boolean {
  for (let node = el.parentNode; node && node.nodeType === 1; node = node.parentNode) {
    const tag = (node as Element).tagName;
    if (tag === 'w:del' || tag === 'w:moveFrom') return true;
  }
  return false;
}

/** Whether an element sits inside `mc:Fallback` (the duplicate copy of an `mc:AlternateContent` block). */
export function isInFallback(el: Element): boolean {
  for (let node = el.parentNode; node && node.nodeType === 1; node = node.parentNode) {
    if ((node as Element).tagName === 'mc:Fallback') return true;
  }
  return false;
}

/**
 * Placeholder text for a chart or picture `<w:drawing>`, or null for other drawings (such as shapes).
 * With `withAlt`, uses `wp:docPr` `descr` or `title` like the Markdown export.
 */
export function drawingMarker(drawing: Element, withAlt = false): string | null {
  const isChart = drawing.getElementsByTagName('c:chart').length > 0;
  const isImage = !isChart && drawing.getElementsByTagName('a:blip').length > 0;
  if (!isChart && !isImage) return null;
  const kind = isChart ? 'Chart' : 'Image';
  if (!withAlt) return `[${kind}]`;
  const about = drawing.getElementsByTagName('wp:docPr')[0];
  const label = (about?.getAttribute('descr') || about?.getAttribute('title') || kind).replace(/[[\]|]/g, '');
  return `[${kind}: ${label}]`;
}

/** What one element of a tree walk adds to the visible text: nothing, unless it is text, a tab or a break. */
export function characterInTree(el: Element): string {
  if (el.tagName === 'w:t') return isRemoved(el) || isUnreadText(el) ? '' : el.textContent ?? '';
  if ((el.parentNode as Element | null)?.tagName !== 'w:r') return '';
  const character = characterOf(el);
  return character !== null && !isRemoved(el) ? character : '';
}

/**
 * The text below `root` in document order, including the text of text boxes. Word writes a text box twice, and only the copy in
 * `mc:Choice` is read: what stands in an `mc:Fallback` below `root` is left out.
 */
export function visibleText(root: Element): string {
  let text = '';
  const all = root.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const el = all[i] as Element;
    if (el.tagName === 'mc:Fallback') i += el.getElementsByTagName('*').length;
    else text += characterInTree(el);
  }
  return text;
}

/** The text of a block that holds several paragraphs, such as a table cell, with `between` between their texts. */
export function blockText(root: Element, between = ' '): string {
  const parts: string[] = [];
  let part = '';
  const all = root.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const el = all[i] as Element;
    if (el.tagName === 'mc:Fallback') {
      i += el.getElementsByTagName('*').length;
      continue;
    }
    if (el.tagName === 'w:p' && part) {
      parts.push(part);
      part = '';
    }
    part += characterInTree(el);
  }
  if (part) parts.push(part);
  return parts.join(between);
}

/** What a child of a run shows in Markdown or HTML, where a tab is a space and every break starts a new line. */
export function exportCharacter(child: Element): string | null {
  const character = characterOf(child);
  if (child.tagName === 'w:t' || character === null) return character;
  if (character === '\t') return ' ';
  return character === PAGE_BREAK || character === COLUMN_BREAK ? '\n' : character;
}

/** The text of a footnote or endnote as an export shows it: its paragraphs joined by a space, a line per break. */
export function exportBlockText(root: Element): string {
  return blockText(root, '\u0000')
    .split('\u0000')
    .map((part) => part.replace(/\t/g, ' ').replace(/[\f\v]/g, '\n').trim())
    .filter(Boolean)
    .join(' ');
}

/** False for text that is empty or only tabs and breaks: such a paragraph can still be a picture or equation node. */
export function hasWords(text: string): boolean {
  return /[^\t\n\f\v]/.test(text);
}

/** A Windows or old Mac line end is one line break. */
export function normalizeLineEnds(text: string): string {
  return text.replace(/\r\n?/g, '\n');
}

function textElement(doc: Document, text: string, tag: 'w:t' | 'w:delText'): Element {
  const element = createWordElement(doc, tag);
  if (/^\s|\s$/.test(text)) element.setAttribute('xml:space', 'preserve');
  element.appendChild(doc.createTextNode(text));
  return element;
}

/**
 * Writes `text` at the end of a run, with tabs, breaks and hyphens as their Word elements. A character that a
 * w:sym of the paragraph stood for is written as that symbol again, so it keeps its font.
 */
export function appendRunText(run: Element, text: string, symbols?: ReadonlyMap<string, Element>): void {
  const doc = run.ownerDocument!;
  if (!text) run.appendChild(textElement(doc, '', 'w:t'));
  const pieces = normalizeLineEnds(text).split(SPECIAL);
  for (const piece of pieces) {
    if (!piece) continue;
    if (piece === '\t') run.appendChild(createWordElement(doc, 'w:tab'));
    else if (piece === '\n') run.appendChild(createWordElement(doc, 'w:br'));
    else if (piece === PAGE_BREAK || piece === COLUMN_BREAK) {
      const br = createWordElement(doc, 'w:br');
      br.setAttribute('w:type', piece === PAGE_BREAK ? 'page' : 'column');
      run.appendChild(br);
    } else if (piece === NO_BREAK_HYPHEN) run.appendChild(createWordElement(doc, 'w:noBreakHyphen'));
    else if (piece === SOFT_HYPHEN) run.appendChild(createWordElement(doc, 'w:softHyphen'));
    else appendPlain(run, piece, symbols);
  }
}

function appendPlain(run: Element, text: string, symbols?: ReadonlyMap<string, Element>): void {
  const doc = run.ownerDocument!;
  let plain = '';
  for (const character of text) {
    const code = character.codePointAt(0)!;
    // XML 1.0 cannot hold these, so writing them would corrupt the file.
    if (code < 0x20 || code === 0xfffe || code === 0xffff) {
      throw Object.assign(new Error(`E_VALIDATION: text holds the control character U+${code.toString(16).padStart(4, '0').toUpperCase()}, which a Word file cannot contain. Remedy: remove it and retry.`), { code: 'E_VALIDATION' });
    }
    const symbol = symbols?.get(character);
    if (!symbol) {
      plain += character;
      continue;
    }
    if (plain) run.appendChild(textElement(doc, plain, 'w:t'));
    plain = '';
    run.appendChild(symbol.cloneNode(true));
  }
  if (plain) run.appendChild(textElement(doc, plain, 'w:t'));
}

/** Turns the text of a run that is being deleted into deleted text. Tabs and breaks stay as they are. */
export function markRunDeleted(run: Element): void {
  for (const child of Array.from(run.childNodes) as Element[]) {
    if (child.nodeType !== 1 || child.tagName !== 'w:t') continue;
    run.replaceChild(textElement(run.ownerDocument!, child.textContent ?? '', 'w:delText'), child);
  }
}

/**
 * The same for a part that is written as a string: `escaped` is text that is already XML-escaped. Text without
 * special characters gives the one w:t it always did.
 */
export function runContentXml(escaped: string, preserve: boolean): string {
  const text = normalizeLineEnds(escaped);
  if (!SPECIAL.test(text)) return `<w:t${preserve ? ' xml:space="preserve"' : ''}>${text}</w:t>`;
  const element: Record<string, string> = {
    '\t': '<w:tab/>', '\n': '<w:br/>', [PAGE_BREAK]: '<w:br w:type="page"/>', [COLUMN_BREAK]: '<w:br w:type="column"/>',
    [NO_BREAK_HYPHEN]: '<w:noBreakHyphen/>', [SOFT_HYPHEN]: '<w:softHyphen/>',
  };
  return text.split(SPECIAL).filter(Boolean).map((piece) => element[piece] ?? `<w:t xml:space="preserve">${piece}</w:t>`).join('');
}

const ancestors = (el: Element, tag: string): Element | null => {
  for (let node = el.parentNode; node && node.nodeType === 1; node = node.parentNode) if ((node as Element).tagName === tag) return node as Element;
  return null;
};

/**
 * The text below `root` with the text of deletions in place, and which kind of change it holds: `deleted` when only deleted
 * text is left, `inserted` when all visible text is an insertion, `changed` when both kinds are mixed with other text.
 */
export function textWithRevisions(root: Element): { text: string; revision?: 'deleted' | 'inserted' | 'changed' } {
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

