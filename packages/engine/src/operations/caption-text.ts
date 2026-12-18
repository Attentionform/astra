// The words of a caption. They are read as a table cell is: marks and `\(formula\)`.
import type { DocumentAST } from '../ast';
import type { DocxParser } from '../parser';
import { createWordElement } from '../ooxml/ns';
import { PPR_CHILD_ORDER, sortChildrenBySchema } from '../ooxml/schema-order';
import { trackDeletedRuns, trackInsertedRuns, type RevisionContext } from '../ooxml/tracked-marks';
import { appendMarkdownRuns } from './insert';
import { sequenceSpan } from './reference';

/** Whether the text of a caption holds a mark or a formula, which only writing it anew can show. */
export function captionHasMarks(text: string): boolean {
  return /\\\(|\[[^\]]*\]\([^)\s]+\)|\*[^*\s][^*]*\*|(^|\W)_[^_]+_(\W|$)|`|~~|<(br|sub|sup|u)[\s/>]/.test(text);
}

/** The run that ends the field. A span gives the whole insertion when the field is inside one, and words can follow it there. */
function endOfField(span: [Element, Element]): Element {
  const [, last] = span;
  if (last.tagName !== 'w:ins' && last.tagName !== 'w:moveTo') return last;
  let depth = 0;
  for (const mark of Array.from(last.getElementsByTagName('w:fldChar'))) {
    const type = mark.getAttribute('w:fldCharType');
    if (type === 'begin') depth += 1;
    else if (type === 'end' && --depth <= 0) return mark.parentNode as Element;
  }
  return last;
}

/** Whether the caption is written anew: its new text has marks, or it holds a formula, which no edit of text can change. */
export function captionIsRewritten(paragraph: Element, text: string): boolean {
  return captionHasMarks(text) || paragraph.getElementsByTagName('m:oMath').length > 0;
}

/** What follows `last` in the paragraph, inside whatever holds it, without the ends of bookmarks. */
function following(paragraph: Element, last: Element): Element[] {
  const found: Element[] = [];
  for (let node: Element = last; node !== paragraph; node = node.parentNode as Element) {
    for (let next = node.nextSibling; next; next = next.nextSibling) {
      if (next.nodeType === 1 && (next as Element).tagName !== 'w:bookmarkEnd') found.push(next as Element);
    }
  }
  return found;
}

/**
 * Writes the caption into its paragraph. A numbering field stays, with its word and its bookmark; what follows it is written anew.
 * With `tracked`, what goes is marked deleted and what comes is marked inserted. Returns the revision ids.
 */
export function writeMarkedCaption(paragraph: Element, text: string, ast: DocumentAST, parser?: DocxParser, tracked?: RevisionContext): number[] {
  const span = sequenceSpan(paragraph, ['figure', 'fig', 'table']);
  const old = span
    ? following(paragraph, endOfField(span))
    : Array.from(paragraph.childNodes).filter((n): n is Element => n.nodeType === 1 && !['w:pPr', 'w:bookmarkStart', 'w:bookmarkEnd'].includes((n as Element).tagName));
  const ids: number[] = [];
  if (tracked) ids.push(...trackDeletedRuns(old, tracked));
  else for (const el of old) el.parentNode?.removeChild(el);
  const rest = span ? text.replace(/^\s*(table|figure|fig\.)\s*\d*(?:\.\d+)*/i, '') : text;
  const words = span && rest === text && text.trim() ? `: ${text}` : rest;
  const before = paragraph.childNodes.length;
  appendMarkdownRuns(paragraph.ownerDocument as Document, paragraph, words, { math: true, ast, parser });
  if (tracked) ids.push(...trackInsertedRuns(Array.from(paragraph.childNodes).slice(before).filter((n): n is Element => n.nodeType === 1), tracked));
  return ids;
}

/** Whether a paragraph stays on the page of the one after it, said on the paragraph itself. */
export function keepWithNext(paragraph: Element, keep: boolean): void {
  let pPr = paragraph.getElementsByTagName('w:pPr')[0];
  if (!pPr || pPr.parentNode !== paragraph) {
    pPr = createWordElement(paragraph.ownerDocument as Document, 'w:pPr');
    paragraph.insertBefore(pPr, paragraph.firstChild);
  }
  for (const old of Array.from(pPr.childNodes)) if ((old as Element).tagName === 'w:keepNext') pPr.removeChild(old);
  const element = createWordElement(paragraph.ownerDocument as Document, 'w:keepNext');
  if (!keep) element.setAttribute('w:val', '0');
  pPr.appendChild(element);
  sortChildrenBySchema(pPr, PPR_CHILD_ORDER);
}
