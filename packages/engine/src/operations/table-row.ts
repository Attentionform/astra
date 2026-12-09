/**
 * A new table row made to look like an existing one. As in Word, only formatting is taken: copied content would
 * bring bookmarks, comment anchors and tracked changes whose ids must stay unique, and notes, pictures and fields
 * the caller did not ask for.
 */
import { createWordElement } from '../ooxml/ns';
import { appendRunText, hasWords, isRemoved, runText, visibleText } from '../ooxml/paragraph-text';
import { markProperties } from '../ooxml/run-model';
import { PPR_CHILD_ORDER, sortChildrenBySchema } from '../ooxml/schema-order';

/** Property children that record a pending change; they belong to the row that has them. */
const REVISION_MARKS = new Set([
  'w:ins', 'w:del', 'w:moveFrom', 'w:moveTo', 'w:cellIns', 'w:cellDel', 'w:cellMerge',
  'w:rPrChange', 'w:pPrChange', 'w:tcPrChange', 'w:trPrChange', 'w:tblPrExChange', 'w:sectPr',
]);

/** Content controls and custom XML may wrap a cell. */
const CELL_WRAPPERS = new Set(['w:sdt', 'w:sdtContent', 'w:customXml']);

function elements(parent: Element): Element[] {
  return (Array.from(parent.childNodes) as Element[]).filter((child) => child.nodeType === 1);
}

function child(parent: Element, tagName: string): Element | undefined {
  return elements(parent).find((el) => el.tagName === tagName);
}

function isInside(el: Element, tagName: string, stop: Element): boolean {
  for (let node = el.parentNode as Element | null; node && node !== stop; node = node.parentNode as Element | null) {
    if (node.tagName === tagName) return true;
  }
  return false;
}

export function propertiesCopy(properties: Element): Element {
  const copy = properties.cloneNode(true) as Element;
  for (const el of Array.from(copy.getElementsByTagName('*')) as Element[]) {
    if (REVISION_MARKS.has(el.tagName)) el.parentNode?.removeChild(el);
  }
  return copy;
}

function cellsOf(parent: Element): Element[] {
  return elements(parent).flatMap((el) => (el.tagName === 'w:tc' ? [el] : CELL_WRAPPERS.has(el.tagName) ? cellsOf(el) : []));
}

/** The paragraph whose look the new cell takes: the first one with text, not counting those of a nested table. */
function modelParagraph(cell: Element): Element | undefined {
  const own = (Array.from(cell.getElementsByTagName('w:p')) as Element[]).filter((p) => !isInside(p, 'w:tbl', cell));
  return own.find((p) => hasWords(visibleText(p))) ?? own[0];
}

/** The first run whose text a reader sees. */
function shownRun(paragraph: Element): Element | undefined {
  return (Array.from(paragraph.getElementsByTagName('w:r')) as Element[]).find((run) => {
    const properties = child(run, 'w:rPr');
    return !isRemoved(run) && hasWords(runText(run)) && !(properties && child(properties, 'w:vanish'));
  });
}

/** The formatting of a run, without the link style when the run is the text of a link: the new text is no link. */
function lookOfRun(run: Element, paragraph: Element): Element | null {
  const properties = child(run, 'w:rPr');
  if (!properties) return null;
  const copy = propertiesCopy(properties);
  const linkStyle = isInside(run, 'w:hyperlink', paragraph) ? child(copy, 'w:rStyle') : undefined;
  if (linkStyle) copy.removeChild(linkStyle);
  return elements(copy).length ? copy : null;
}

/** Sets the formatting of the paragraph mark, which text typed into an empty paragraph takes. */
function setMarkLook(paragraph: Element, look: Element | null): void {
  let pPr = child(paragraph, 'w:pPr');
  if (!pPr) {
    if (!look) return;
    pPr = createWordElement(paragraph.ownerDocument!, 'w:pPr');
    paragraph.appendChild(pPr);
  }
  const old = child(pPr, 'w:rPr');
  if (old) pPr.removeChild(old);
  if (look) pPr.appendChild(look);
  sortChildrenBySchema(pPr, PPR_CHILD_ORDER);
}

/** A new cell with the cell properties and the paragraph and run formatting of `source`, holding `text`. */
export function cellLike(source: Element, text: string): Element {
  const doc = source.ownerDocument!;
  const cell = createWordElement(doc, 'w:tc');
  const tcPr = child(source, 'w:tcPr');
  if (tcPr) cell.appendChild(propertiesCopy(tcPr));
  const paragraph = createWordElement(doc, 'w:p');
  cell.appendChild(paragraph);

  const model = modelParagraph(source);
  const pPr = model && child(model, 'w:pPr');
  if (pPr) paragraph.appendChild(propertiesCopy(pPr));
  const shown = model && shownRun(model);
  const look = shown ? lookOfRun(shown, model) : model ? markProperties(model) : null;

  if (text) {
    const run = createWordElement(doc, 'w:r');
    if (look) run.appendChild(look);
    appendRunText(run, text);
    paragraph.appendChild(run);
  } else if (shown) {
    setMarkLook(paragraph, look);
  }
  return cell;
}

/** A row with the table-row and cell formatting of `source`, holding `texts` in its cells from the left. */
export function rowLike(source: Element, texts: readonly unknown[]): Element {
  const row = createWordElement(source.ownerDocument!, 'w:tr');
  for (const el of elements(source)) {
    if (el.tagName === 'w:tblPrEx' || el.tagName === 'w:trPr') row.appendChild(propertiesCopy(el));
  }
  cellsOf(source).forEach((cell, index) => row.appendChild(cellLike(cell, String(texts[index] ?? ''))));
  return row;
}
