// The words of a caption. They are read as a table cell is: marks and `\(formula\)`.
import type { DocumentAST } from '../ast';
import type { DocxParser } from '../parser';
import { createWordElement } from '../ooxml/ns';
import { PPR_CHILD_ORDER, sortChildrenBySchema } from '../ooxml/schema-order';
import { appendMarkdownRuns } from './insert';
import { sequenceSpan } from './reference';

/** Whether the text of a caption holds a mark or a formula, which only writing it anew can show. */
export function captionHasMarks(text: string): boolean {
  return /\\\(|\*[^*\s][^*]*\*|(^|\W)_[^_]+_(\W|$)|`|~~|<(br|sub|sup|u)[\s/>]/.test(text);
}

/** Writes the caption into its paragraph. A numbering field stays, with its word and its bookmark; what follows it is written anew. */
export function writeMarkedCaption(paragraph: Element, text: string, ast: DocumentAST, parser?: DocxParser): void {
  const span = sequenceSpan(paragraph, ['figure', 'fig', 'table']);
  let keep: Element | null = null;
  if (span) {
    keep = span[1];
    while (keep.nextSibling && (keep.nextSibling as Element).tagName === 'w:bookmarkEnd') keep = keep.nextSibling as Element;
  }
  for (let child = paragraph.lastChild; child && child !== keep && (child as Element).tagName !== 'w:pPr';) {
    const before = child.previousSibling;
    paragraph.removeChild(child);
    child = before;
  }
  const rest = span ? text.replace(/^\s*(table|figure|fig\.)\s*\d*(?:\.\d+)*/i, '') : text;
  const words = span && rest === text && text.trim() ? `: ${text}` : rest;
  appendMarkdownRuns(paragraph.ownerDocument as Document, paragraph, words, { math: true, ast, parser });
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
