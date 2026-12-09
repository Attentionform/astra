/**
 * Revision marks on the paragraph mark. Word writes a typed paragraph as inserted text and an inserted paragraph
 * mark; without the mark, Reject All leaves the empty paragraph behind.
 */
import { createWordElement, stampRevision } from './ns';
import { PPR_CHILD_ORDER, RPR_CHILD_ORDER, sortChildrenBySchema } from './schema-order';

const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const child = (parent: Element, name: string): Element | undefined =>
  Array.from(parent.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === name && (n as Element).namespaceURI === WORD_NS);

/** Mark the paragraph mark of `paragraph` as inserted (`w:ins`) or deleted (`w:del`), keeping any mark properties. */
export function markParagraphMark(paragraph: Element, kind: 'ins' | 'del', id: number, author: string, date: string): void {
  const doc = paragraph.ownerDocument!;
  let pPr = child(paragraph, 'pPr');
  if (!pPr) {
    pPr = createWordElement(doc, 'w:pPr');
    paragraph.insertBefore(pPr, paragraph.firstChild);
  }
  let rPr = child(pPr, 'rPr');
  if (!rPr) {
    rPr = createWordElement(doc, 'w:rPr');
    pPr.appendChild(rPr);
    sortChildrenBySchema(pPr, PPR_CHILD_ORDER);
  }
  for (const old of ['ins', 'del', 'moveFrom', 'moveTo']) {
    const existing = child(rPr, old);
    if (existing) rPr.removeChild(existing);
  }
  const mark = createWordElement(doc, `w:${kind}`);
  stampRevision(mark, id, author, date);
  rPr.insertBefore(mark, rPr.firstChild);
  sortChildrenBySchema(rPr, RPR_CHILD_ORDER);
}
