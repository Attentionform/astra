/**
 * Tracked content that an edit adds. An edit such as a link, a note reference, a field, an equation, a callout or a
 * cover page puts new elements into the document. `trackAddedContent` finds what is new after the edit ran and records
 * it as an insertion: a new block (paragraph, table, content control) is marked inserted whole, and new runs, links and
 * math next to existing content are wrapped in `w:ins`. Rejecting then removes exactly what the edit added.
 *
 * It does not know what the edit does, so it serves every edit that only adds. Edits that replace or remove content
 * must keep the old content as a deletion; they are not handled here.
 */
import { markParagraphMark, trackInsertedBlock, trackInsertedRuns, type RevisionContext } from './tracked-marks';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const kids = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);
const local = (el: Element): string => el.localName ?? el.tagName.replace(/^.*:/, '');

const BLOCKS = new Set(['p', 'tbl', 'sdt']);
const INLINE = new Set(['r', 'hyperlink', 'smartTag', 'fldSimple', 'bdo', 'dir', 'customXml']);

function allElements(root: Element): Element[] {
  const out: Element[] = [];
  const walk = (el: Element): void => {
    out.push(el);
    for (const c of kids(el)) walk(c);
  };
  walk(root);
  return out;
}

/** Whether `el` stands where blocks stand: in the body, a cell, a content control's content, a header, a note. */
const inBlockContext = (el: Element): boolean => {
  const parent = el.parentNode as Element | null;
  if (!parent || parent.nodeType !== 1) return false;
  return ['body', 'tc', 'sdtContent', 'hdr', 'ftr', 'footnote', 'endnote', 'comment', 'txbxContent', 'docPartBody'].includes(local(parent));
};

/**
 * Run `mutate`, then mark everything new under `roots` as inserted. Returns what `mutate` returns and the revision ids
 * it recorded.
 */
export async function trackAddedContent<T>(roots: Element[], ctx: RevisionContext, mutate: () => Promise<T> | T): Promise<{ result: T; ids: number[] }> {
  const known = new WeakSet<Element>();
  for (const root of roots) for (const el of allElements(root)) known.add(el);
  const result = await mutate();
  const ids: number[] = [];
  const fresh: Element[] = [];
  const visit = (el: Element): void => {
    for (const c of kids(el)) {
      if (!known.has(c)) fresh.push(c);
      else visit(c);
    }
  };
  for (const root of roots) if (root.parentNode) visit(root);
  // Group new inline siblings so that neighbours share one insertion.
  const handled = new Set<Element>();
  for (const el of fresh) {
    if (handled.has(el)) continue;
    const isW = el.namespaceURI === W;
    const name = local(el);
    if (isW && BLOCKS.has(name) && inBlockContext(el)) {
      handled.add(el);
      ids.push(...trackInsertedBlock(el, ctx));
    } else if ((isW && INLINE.has(name)) || (el.namespaceURI === M && (name === 'oMath' || name === 'oMathPara'))) {
      const parent = el.parentNode as Element;
      // A new inline element inside a block that is itself new was handled with that block.
      const parentIsFresh = fresh.includes(parent) || !known.has(parent);
      if (parentIsFresh) continue;
      const run: Element[] = [];
      for (let n: Node | null = el; n; n = n.nextSibling) {
        if (n.nodeType !== 1) continue;
        const sib = n as Element;
        if (fresh.includes(sib) && (sib === el || (sib.namespaceURI === W && INLINE.has(local(sib))) || sib.namespaceURI === M)) { run.push(sib); handled.add(sib); } else break;
      }
      ids.push(...trackInsertedRuns(run, ctx));
    }
  }
  return { result, ids };
}

/**
 * Record a new section break the way Word does: the break sits in a paragraph of its own whose paragraph mark is
 * inserted. The edit put the break into the paragraph before the split; this moves it to a new empty paragraph after
 * that one and marks the new paragraph mark. Rejecting removes the paragraph and with it the break. `placed` is told of
 * each new paragraph, so the caller can list it among the document's blocks.
 */
export async function trackSectionBreak<T>(
  body: Element,
  ctx: RevisionContext,
  mutate: () => Promise<T> | T,
  placed: (breakParagraph: Element, after: Element) => void,
): Promise<{ result: T; ids: number[] }> {
  const known = new WeakSet<Element>();
  for (const el of Array.from(body.getElementsByTagNameNS(W, 'sectPr'))) known.add(el);
  const result = await mutate();
  const ids: number[] = [];
  for (const sect of Array.from(body.getElementsByTagNameNS(W, 'sectPr'))) {
    if (known.has(sect)) continue;
    const pPr = sect.parentNode as Element | null;
    const paragraph = pPr?.parentNode as Element | null;
    if (!pPr || local(pPr) !== 'pPr' || !paragraph || local(paragraph) !== 'p') continue;
    const doc = paragraph.ownerDocument!;
    const fresh = doc.createElementNS(W, 'w:p');
    const freshPr = doc.createElementNS(W, 'w:pPr');
    fresh.appendChild(freshPr);
    pPr.removeChild(sect);
    freshPr.appendChild(sect);
    paragraph.parentNode!.insertBefore(fresh, paragraph.nextSibling);
    const id = ctx.next();
    markParagraphMark(fresh, 'ins', id, ctx.author, ctx.date);
    ids.push(id);
    if (!kids(pPr).length) paragraph.removeChild(pPr);
    placed(fresh, paragraph);
  }
  return { result, ids };
}
