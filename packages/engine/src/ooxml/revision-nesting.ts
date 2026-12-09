/**
 * Own and other authors' pending changes, as Word keeps them. After a tracked edit in a paragraph:
 *  - deleting text that the same author inserted removes it outright (no deletion is recorded);
 *  - inserting text inside the same author's insertion joins that insertion;
 *  - inserting text inside another author's insertion makes a sibling insertion: the other author's insertion is split around it;
 *  - deleting another author's insertion nests a deletion inside it (this is already the form the edit writes).
 * Word checks this with its own identity; the author here is the one the edit was made as.
 */
import { stampRevision } from './ns';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const kids = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);
const local = (el: Node): string => (el as Element).localName ?? ((el as Element).tagName ?? '').replace(/^.*:/, '');
const authorOf = (el: Element): string => el.getAttributeNS(W, 'author') ?? el.getAttribute('w:author') ?? '';
const idOf = (el: Element): number => Number(el.getAttributeNS(W, 'id') ?? el.getAttribute('w:id') ?? NaN);

function ancestorIns(el: Element): Element | null {
  for (let n = el.parentNode; n && n.nodeType === 1; n = n.parentNode) if (local(n) === 'ins') return n as Element;
  return null;
}

/**
 * Settle the revisions of `paragraph` that an edit by `author` made. `ids` are the ids the edit reported; the ids of
 * revisions that no longer exist are dropped and ids of new ones are added. Returns the ids to report.
 */
export function settleNestedRevisions(paragraph: Element, author: string, ids: number[], nextId: () => number, date: string): number[] {
  const gone = new Set<number>();
  const revisions = (name: string): Element[] => Array.from(paragraph.getElementsByTagNameNS(W, name));

  // Own text deleted: it was never anyone else's, so it goes without a trace.
  for (const del of revisions('del')) {
    if (authorOf(del) !== author || !ids.includes(idOf(del))) continue;
    const outer = ancestorIns(del);
    if (!outer || authorOf(outer) !== author) continue;
    gone.add(idOf(del));
    del.parentNode!.removeChild(del);
    if (!kids(outer).length) { gone.add(idOf(outer)); outer.parentNode!.removeChild(outer); }
  }

  for (const ins of revisions('ins')) {
    if (!ids.includes(idOf(ins))) continue;
    const outer = ancestorIns(ins);
    if (!outer) continue;
    if (authorOf(outer) === authorOf(ins)) {
      // Own insertion inside own insertion: join them.
      gone.add(idOf(ins));
      while (ins.firstChild) ins.parentNode!.insertBefore(ins.firstChild, ins);
      ins.parentNode!.removeChild(ins);
    } else if (ins.parentNode === outer) {
      // Another author's insertion is split around this one: the text after it goes into a copy of that insertion.
      // The copy belongs to the other author, so its id is not one of the ids this edit reports.
      const after = outer.cloneNode(false) as Element;
      while (ins.nextSibling) after.appendChild(ins.nextSibling);
      outer.parentNode!.insertBefore(ins, outer.nextSibling);
      if (kids(after).length) {
        stampRevision(after, nextId(), authorOf(outer), outer.getAttributeNS(W, 'date') ?? date);
        ins.parentNode!.insertBefore(after, ins.nextSibling);
      }
      if (!kids(outer).length) outer.parentNode!.removeChild(outer);
    }
  }
  const kept = ids.filter((id) => !gone.has(id));
  return kept;
}

/**
 * The paragraph mark of `paragraph` was inserted and deleted by the same author: the paragraph never existed for anyone
 * else, so it goes. True when the paragraph was removed (only when nothing but the mark is left in it).
 */
export function ownInsertedParagraphVanishes(paragraph: Element, author: string): boolean {
  const pPr = kids(paragraph).find((el) => local(el) === 'pPr');
  const rPr = pPr && kids(pPr).find((el) => local(el) === 'rPr');
  if (!rPr) return false;
  const ins = kids(rPr).find((el) => local(el) === 'ins');
  const del = kids(rPr).find((el) => local(el) === 'del');
  if (!ins || !del || authorOf(ins) !== author || authorOf(del) !== author) return false;
  const live = kids(paragraph).some((el) => local(el) !== 'pPr' && !['bookmarkStart', 'bookmarkEnd', 'proofErr'].includes(local(el)));
  if (live) return false;
  paragraph.parentNode?.removeChild(paragraph);
  return true;
}
