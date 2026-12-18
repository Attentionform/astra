/** The text of a table cell that carries inline Markdown or a formula, written with the marks that `insert table` reads. */
import type { DocumentAST } from '../ast';
import type { DocxParser } from '../parser';
import { cellParagraphs } from '../ooxml/cell-paragraphs';
import { createWordElement } from '../ooxml/ns';
import { visibleText } from '../ooxml/paragraph-text';
import { dropPlaceholderStyle, hasPlaceholderStyle } from '../ooxml/placeholder-text';
import { markProperties, writeCellText, type RunEditOptions } from '../ooxml/run-model';
import { RPR_CHILD_ORDER, sortChildrenBySchema } from '../ooxml/schema-order';
import { markParagraphMark, trackDeletedContent, trackInsertedRuns, type RevisionContext } from '../ooxml/tracked-marks';
import { appendMarkdownRuns, readCellMarks } from './insert';

/** Where the relationship of a link in a cell is written. */
export interface CellTextTarget {
  ast?: DocumentAST;
  parser?: DocxParser;
}

const elementsOf = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);

/** A run's formatting without what makes it the text of a link: the new text is no link. */
export function lookOfRun(run: Element, linked: boolean): Element | null {
  const properties = elementsOf(run).find((el) => el.tagName === 'w:rPr');
  if (!properties) return null;
  const copy = properties.cloneNode(true) as Element;
  for (const el of elementsOf(copy)) if (el.tagName === 'w:rPrChange' || (linked && el.tagName === 'w:rStyle')) copy.removeChild(el);
  return elementsOf(copy).length ? copy : null;
}

/** The formatting most of the cell's text has, which the new text takes; the marks add to it. */
function lookOfCell(paragraphs: readonly Element[]): Element | null {
  let best: { run: Element; length: number; linked: boolean } | null = null;
  for (const paragraph of paragraphs) {
    for (const run of Array.from(paragraph.getElementsByTagName('w:r'))) {
      const length = visibleText(run).length;
      if (length > (best?.length ?? 0)) best = { run, length, linked: (run.parentNode as Element).tagName === 'w:hyperlink' };
    }
  }
  if (best) return lookOfRun(best.run, best.linked);
  return paragraphs[0] ? markProperties(paragraphs[0]) : null;
}

/** Appends `text` to a paragraph as marked-up runs and equations that also take `look`. Returns what was appended. */
export function appendCellRuns(doc: Document, paragraph: Element, text: string, look: Element | null, target: CellTextTarget): Element[] {
  const before = paragraph.childNodes.length;
  appendMarkdownRuns(doc, paragraph, text, { markdown: true, math: true, ast: target.ast, parser: target.parser });
  const added = Array.from(paragraph.childNodes).slice(before).filter((n): n is Element => n.nodeType === 1);
  if (!look) return added;
  const runs = added.flatMap((el) => (el.tagName === 'w:r' ? [el] : el.tagName === 'w:hyperlink' ? Array.from(el.getElementsByTagName('w:r')) : []));
  for (const run of runs) {
    let properties = elementsOf(run).find((el) => el.tagName === 'w:rPr');
    if (!properties) {
      properties = createWordElement(doc, 'w:rPr');
      run.insertBefore(properties, run.firstChild);
    }
    const own = new Set(elementsOf(properties).map((el) => el.tagName));
    for (const el of elementsOf(look)) if (!own.has(el.tagName)) properties.appendChild(el.cloneNode(true));
    sortChildrenBySchema(properties, RPR_CHILD_ORDER);
    if (hasPlaceholderStyle(properties)) dropPlaceholderStyle(properties);
  }
  return added;
}

/** What marked-up text may take the place of. Anything else in the cell would be lost without being asked for. */
function assertReplaceable(paragraphs: readonly Element[], removeFields: boolean, what = 'cell'): void {
  const runContent = new Set(['w:rPr', 'w:t', 'w:delText', 'w:tab', 'w:br', 'w:cr', 'w:noBreakHyphen', 'w:softHyphen', 'w:sym', 'w:lastRenderedPageBreak', ...(removeFields ? ['w:fldChar', 'w:instrText', 'w:delInstrText'] : [])]);
  const inParagraph = new Set(['w:pPr', 'w:r', 'w:hyperlink', 'm:oMath', 'm:oMathPara', 'w:proofErr', 'w:bookmarkStart', 'w:bookmarkEnd', 'w:ins', 'w:del', ...(removeFields ? ['w:fldSimple'] : [])]);
  const refuse = (el: Element): never => {
    throw new Error(
      `E_VALIDATION: the ${what} holds ${el.tagName}, which marked-up text or a formula cannot replace. ` +
        'Remedy: pass plain text, which keeps what is there, or pass removeFields: true when it is a field.'
    );
  };
  for (const paragraph of paragraphs) {
    for (const child of elementsOf(paragraph)) if (!inParagraph.has(child.tagName)) refuse(child);
    for (const run of Array.from(paragraph.getElementsByTagName('w:r'))) for (const child of elementsOf(run)) if (!runContent.has(child.tagName)) refuse(child);
  }
}

/** The new text is one paragraph, so the others go: removed, or for a tracked edit their paragraph marks deleted. */
function dropExtraParagraphs(cell: Element, paragraphs: readonly Element[], tracked?: RevisionContext): number[] {
  // Only neighbours directly in the cell: a table or a content control between them needs its paragraphs.
  const children = elementsOf(cell);
  if (paragraphs.length < 2 || paragraphs.some((p, i) => p.parentNode !== cell || (i > 0 && children.indexOf(p) !== children.indexOf(paragraphs[i - 1]) + 1))) return [];
  if (tracked) {
    return paragraphs.slice(0, -1).map((paragraph) => {
      const id = tracked.next();
      markParagraphMark(paragraph, 'del', id, tracked.author, tracked.date);
      return id;
    });
  }
  for (const paragraph of paragraphs.slice(1)) {
    for (const bookmark of elementsOf(paragraph).filter((el) => el.tagName === 'w:bookmarkStart' || el.tagName === 'w:bookmarkEnd')) paragraphs[0].appendChild(bookmark);
    cell.removeChild(paragraph);
  }
  return [];
}

/** Sets the text of a cell. Returns the revision ids of a tracked edit. */
export function setCellText(cell: Element, text: string, options: RunEditOptions, target: CellTextTarget): number[] {
  const read = readCellMarks(text);
  const paragraphs = cellParagraphs(cell);
  const hasMath = paragraphs.some((p) => p.getElementsByTagName('m:oMath').length > 0);
  // Plain text over plain text is compared piece by piece, so that the formatting of what stays is kept.
  if (!read.marked && !hasMath) return writeCellText(cell, read.text, options);
  if (paragraphs.map(visibleText).join('') === text) return [];
  if (paragraphs.length === 0) {
    const created = createWordElement(cell.ownerDocument!, 'w:p');
    cell.appendChild(created);
    paragraphs.push(created);
  }
  const ids = rewriteMarked(paragraphs, text, options, target, 'cell');
  ids.push(...dropExtraParagraphs(cell, paragraphs, options.tracked ? { author: options.author, date: options.date, next: options.nextId } : undefined));
  return ids;
}

/** Puts marked-up text in the place of all that the paragraphs hold, formulas included; it goes into the first of them. */
export function rewriteMarked(paragraphs: readonly Element[], text: string, options: RunEditOptions, target: CellTextTarget, what: string): number[] {
  assertReplaceable(paragraphs, options.fields === 'replace', what);
  const look = lookOfCell(paragraphs);
  const context = { author: options.author, date: options.date, next: options.nextId };
  const ids: number[] = [];
  for (const paragraph of paragraphs) {
    if (options.tracked) ids.push(...trackDeletedContent(paragraph, context));
    else for (const child of elementsOf(paragraph)) if (!['w:pPr', 'w:bookmarkStart', 'w:bookmarkEnd'].includes(child.tagName)) paragraph.removeChild(child);
  }
  const added = appendCellRuns(paragraphs[0].ownerDocument!, paragraphs[0], text, look, target);
  if (options.tracked) ids.push(...trackInsertedRuns(added, context));
  return ids;
}
