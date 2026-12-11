/**
 * The bookmark that ends a document: footers of the report and proposal templates count their pages with `PAGEREF _AstraEnd`, which Word
 * and LibreOffice both compute and which follows the numbering as it runs (it restarts after the cover). `SECTIONPAGES` is computed by
 * Word only. The bookmark has to sit in the last paragraph of the body, so a save moves it there when content has been added after it.
 */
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
