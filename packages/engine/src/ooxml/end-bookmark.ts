/**
 * The bookmark that ends a document: footers of the report and proposal templates count their pages with `PAGEREF _AstraEnd`, which Word
 * and LibreOffice both compute and which follows the numbering as it runs (it restarts after the cover). `SECTIONPAGES` is computed by
 * Word only. The bookmark has to sit in the last paragraph of the body, so a save moves it there when content has been added after it.
 */
import { createWordElement } from './ns';

export const END_BOOKMARK = '_AstraEnd';

const childrenOf = (el: Element, tag: string): Element[] =>
  Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).tagName === tag);

/** Moves the end bookmark into the last paragraph of the body. Does nothing when the document has none, or it is there already. */
export function keepEndBookmark(dom: Document): void {
  const body = dom.getElementsByTagName('w:body')[0];
  if (!body) return;
  const starts = Array.from(dom.getElementsByTagName('w:bookmarkStart')).filter((el) => el.getAttribute('w:name') === END_BOOKMARK);
  if (starts.length !== 1) return;
  const start = starts[0];
  const id = start.getAttribute('w:id');
  const end = Array.from(dom.getElementsByTagName('w:bookmarkEnd')).find((el) => el.getAttribute('w:id') === id);
  const paragraphs = childrenOf(body, 'w:p');
  const last = paragraphs[paragraphs.length - 1];
  if (!last || !end || start.parentNode === last) return;
  start.parentNode?.removeChild(start);
  end.parentNode?.removeChild(end);
  last.appendChild(start);
  last.appendChild(end);
}

/**
 * Makes sure that the body has the end bookmark in its last paragraph, for a footer or header that counts the pages with it. A body that ends
 * with something else, such as a table, gets a closing paragraph of almost no height.
 */
export function ensureEndBookmark(dom: Document): void {
  const body = dom.getElementsByTagName('w:body')[0];
  if (!body) return;
  if (Array.from(dom.getElementsByTagName('w:bookmarkStart')).some((el) => el.getAttribute('w:name') === END_BOOKMARK)) {
    keepEndBookmark(dom);
    return;
  }
  const blocks = Array.from(body.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).tagName !== 'w:sectPr');
  let last = blocks[blocks.length - 1];
  const make = (tag: string, attrs: Record<string, string> = {}): Element => {
    const el = createWordElement(dom, tag);
    for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v);
    return el;
  };
  if (!last || last.tagName !== 'w:p') {
    last = make('w:p');
    const pPr = make('w:pPr');
    pPr.appendChild(make('w:spacing', { 'w:before': '0', 'w:after': '0', 'w:line': '20', 'w:lineRule': 'exact' }));
    last.appendChild(pPr);
    body.insertBefore(last, childrenOf(body, 'w:sectPr')[0] ?? null);
  }
  const used = Array.from(dom.getElementsByTagName('w:bookmarkStart')).map((el) => Number(el.getAttribute('w:id')) || 0);
  const id = String(Math.max(0, ...used) + 1);
  last.appendChild(make('w:bookmarkStart', { 'w:id': id, 'w:name': END_BOOKMARK }));
  last.appendChild(make('w:bookmarkEnd', { 'w:id': id }));
}
