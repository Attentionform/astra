/**
 * The bookmark that ends a document: footers of the report and proposal templates count their pages with `PAGEREF _AstraEnd`, which Word
 * and LibreOffice both compute and which follows the numbering as it runs (it restarts after the cover). `SECTIONPAGES` is computed by
 * Word only. The bookmark has to sit in the last paragraph of the body, so a save moves it there when content has been added after it.
 */
import { elementsNamed } from './elements-named';
import { createWordElement } from './ns';

export const END_BOOKMARK = '_AstraEnd';

const childrenOf = (el: Element, tag: string): Element[] =>
  Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).tagName === tag);

/** True when a run of the paragraph holds something: text, a break, a drawing, a field. */
const hasContent = (p: Element): boolean => Array.from(p.getElementsByTagName('w:r')).some((run) =>
  Array.from(run.childNodes).some((n) => n.nodeType === 1 && (n as Element).tagName !== 'w:rPr' && !((n as Element).tagName === 'w:t' && !n.textContent)));

/** Which bookmark, and the end of which part of the body. */
export interface EndBookmarkPlace {
  name?: string;
  /** A section, counted from 0; without it the end of the body. */
  section?: number;
}

/** The blocks of the body, or of one of its sections, in order. A paragraph that carries a section break ends its section. */
function blocksOf(body: Element, section: number | undefined): Element[] {
  const blocks = Array.from(body.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).tagName !== 'w:sectPr');
  if (section === undefined) return blocks;
  let index = 0;
  const inSection: Element[] = [];
  for (const block of blocks) {
    if (index === section) inSection.push(block);
    if (block.tagName === 'w:p' && childrenOf(block, 'w:pPr').some((pPr) => childrenOf(pPr, 'w:sectPr').length > 0)) index++;
  }
  return inSection;
}

/**
 * Keeps the end bookmark in the last paragraph. It moves there when content was added after it. When a footer or header counts the pages with it
 * (`asked`), it is also made again after it was deleted, and a body that ends with something else, such as a table, gets a closing paragraph of
 * almost no height to hold it. `asked` is only called when something has to change.
 */
export function keepEndBookmark(dom: Document, asked: () => boolean, place: EndBookmarkPlace = {}): void {
  const name = place.name ?? END_BOOKMARK;
  const body = elementsNamed(dom, 'w:body')[0];
  if (!body) return;
  const all = elementsNamed(dom, 'w:bookmarkStart');
  const starts = all.filter((el) => el.getAttribute('w:name') === name);
  if (starts.length > 1) return;
  const start = starts[0];
  const id = start?.getAttribute('w:id') ?? String(Math.max(0, ...all.map((el) => Number(el.getAttribute('w:id')) || 0)) + 1);
  const end = start ? elementsNamed(dom, 'w:bookmarkEnd').find((el) => el.getAttribute('w:id') === id) : undefined;
  if (start && !end) return;
  const blocks = blocksOf(body, place.section);
  const final = blocks[blocks.length - 1];
  // LibreOffice drops an empty paragraph that carries a section break, and the bookmark with it, so the end of a section gets a space.
  const lost = place.section !== undefined && final?.tagName === 'w:p' && !hasContent(final);
  if (start && final && start.parentNode === final && !lost) return;
  const needed = asked();
  if (!start && !needed) return;

  const make = (tag: string, attrs: Record<string, string> = {}): Element => {
    const el = createWordElement(dom, tag);
    for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v);
    return el;
  };
  let holder = final?.tagName === 'w:p' ? final : undefined;
  if (!holder && needed) {
    holder = make('w:p');
    const pPr = make('w:pPr');
    pPr.appendChild(make('w:spacing', { 'w:before': '0', 'w:after': '0', 'w:line': '20', 'w:lineRule': 'exact' }));
    holder.appendChild(pPr);
    body.insertBefore(holder, childrenOf(body, 'w:sectPr')[0] ?? null);
  }
  holder ??= blocks.filter((block) => block.tagName === 'w:p').pop();
  if (!holder) return;
  if (lost && holder === final) {
    const run = make('w:r');
    const text = make('w:t', { 'xml:space': 'preserve' });
    text.appendChild(dom.createTextNode(' '));
    run.appendChild(text);
    holder.appendChild(run);
  }
  if (start?.parentNode === holder) return;
  start?.parentNode?.removeChild(start);
  end?.parentNode?.removeChild(end);
  holder.appendChild(start ?? make('w:bookmarkStart', { 'w:id': id, 'w:name': name }));
  holder.appendChild(end ?? make('w:bookmarkEnd', { 'w:id': id }));
}

/** Makes sure that the body has the end bookmark, for a footer or header that is about to count the pages with it. */
export function ensureEndBookmark(dom: Document, place: EndBookmarkPlace = {}): void {
  keepEndBookmark(dom, () => true, place);
}
