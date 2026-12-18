/**
 * Revision marks on the paragraph mark. Word writes a typed paragraph as inserted text and an inserted paragraph
 * mark; without the mark, Reject All leaves the empty paragraph behind.
 */
import { createWordElement, stampRevision } from './ns';
import { PPR_CHILD_ORDER, RPR_CHILD_ORDER, TCPR_CHILD_ORDER, TRPR_CHILD_ORDER, sortChildrenBySchema } from './schema-order';

const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const child = (parent: Element, name: string): Element | undefined =>
  Array.from(parent.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === name && (n as Element).namespaceURI === WORD_NS);

/** Mark the paragraph mark of `paragraph` as inserted (`w:ins`) or deleted (`w:del`), keeping any mark properties. */
export function markParagraphMark(paragraph: Element, kind: 'ins' | 'del' | 'moveFrom' | 'moveTo', id: number, author: string, date: string): void {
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
  // A deleted mark keeps a pending insertion of the mark: Word holds both, the insertion first.
  for (const old of kind === 'del' ? ['del', 'moveFrom', 'moveTo'] : ['ins', 'del', 'moveFrom', 'moveTo']) {
    const existing = child(rPr, old);
    if (existing) rPr.removeChild(existing);
  }
  const mark = createWordElement(doc, `w:${kind}`);
  stampRevision(mark, id, author, date);
  rPr.insertBefore(mark, rPr.firstChild);
  sortChildrenBySchema(rPr, RPR_CHILD_ORDER);
  // The marks of the paragraph mark come first, in the order insertion, deletion, move from, move to.
  const marks = ['ins', 'del', 'moveFrom', 'moveTo'].map((name) => child(rPr!, name)).filter((m): m is Element => !!m);
  for (const m of marks) rPr.removeChild(m);
  for (const m of marks.reverse()) rPr.insertBefore(m, rPr.firstChild);
}

/** Who made a revision, when, and where its next id comes from. */
export interface RevisionContext {
  author: string;
  date: string;
  next: () => number;
}

const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const nameOf = (el: Element): string => el.localName ?? el.tagName.replace(/^.*:/, '');
const isW = (el: Element): boolean => el.namespaceURI === WORD_NS;
const elementChildren = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);

/** Run-level containers that cannot sit inside w:ins themselves (their runs get wrapped instead). */
const RUN_CONTAINERS = new Set(['hyperlink', 'smartTag', 'bdo', 'dir', 'fldSimple', 'customXml']);
/** Zero-width markers that stay where they are. */
const LEFT_ALONE = new Set(['bookmarkStart', 'bookmarkEnd', 'proofErr', 'permStart', 'permEnd', 'commentRangeStart', 'commentRangeEnd', 'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd', 'pPr']);
const ALREADY_MARKED = new Set(['ins', 'del', 'moveFrom', 'moveTo']);

function newMark(doc: Document, kind: string, ctx: RevisionContext, ids: number[]): Element {
  const mark = createWordElement(doc, `w:${kind}`);
  const id = ctx.next();
  ids.push(id);
  stampRevision(mark, id, ctx.author, ctx.date);
  return mark;
}

/** Wrap the runs of `container` (a paragraph or a run container) in w:ins, in groups of neighbours. */
function wrapRunsInInsertion(container: Element, ctx: RevisionContext, ids: number[], wrapper: 'ins' | 'del' | 'moveFrom' | 'moveTo' = 'ins'): void {
  const doc = container.ownerDocument!;
  let group: Element | null = null;
  const closeGroup = () => { group = null; };
  for (const child of elementChildren(container)) {
    const name = nameOf(child);
    if (isW(child) && LEFT_ALONE.has(name)) continue;
    if (isW(child) && name === 'ins' && wrapper === 'del') {
      // Deleting text that is still a pending insertion nests the deletion inside the insertion, as Word does.
      closeGroup();
      wrapRunsInInsertion(child, ctx, ids, wrapper);
      continue;
    }
    if (isW(child) && ALREADY_MARKED.has(name)) { closeGroup(); continue; }
    if (isW(child) && RUN_CONTAINERS.has(name)) { closeGroup(); wrapRunsInInsertion(child, ctx, ids, wrapper); continue; }
    if (isW(child) && name === 'sdt') {
      closeGroup();
      const inner = elementChildren(child).find((c) => nameOf(c) === 'sdtContent');
      if (inner) wrapRunsInInsertion(inner, ctx, ids, wrapper);
      continue;
    }
    const wrappable = (isW(child) && name === 'r') || (child.namespaceURI === M_NS && (name === 'oMath' || name === 'oMathPara'));
    if (!wrappable) { closeGroup(); continue; }
    if (!group) {
      group = newMark(doc, wrapper, ctx, ids);
      container.insertBefore(group, child);
    }
    group.appendChild(child);
  }
}

/**
 * Mark a block that is new (a paragraph, a table, a content control around blocks) as inserted: the runs of every
 * paragraph in `w:ins`, every paragraph mark inserted, and every row of a table inserted. Rejecting then removes the
 * block whole. Returns the revision ids it made.
 */
export function trackInsertedBlock(block: Element, ctx: RevisionContext): number[] {
  const ids: number[] = [];
  const visit = (el: Element): void => {
    const name = nameOf(el);
    if (!isW(el)) return;
    if (name === 'p') {
      wrapRunsInInsertion(el, ctx, ids);
      const id = ctx.next();
      ids.push(id);
      markParagraphMark(el, 'ins', id, ctx.author, ctx.date);
    } else if (name === 'tbl') {
      for (const row of elementChildren(el).filter((c) => nameOf(c) === 'tr')) {
        const doc = row.ownerDocument!;
        let trPr = elementChildren(row).find((c) => nameOf(c) === 'trPr');
        if (!trPr) {
          trPr = createWordElement(doc, 'w:trPr');
          const after = elementChildren(row).find((c) => nameOf(c) === 'tblPrEx');
          row.insertBefore(trPr, after ? after.nextSibling : row.firstChild);
        }
        trPr.appendChild(newMark(doc, 'ins', ctx, ids));
        sortChildrenBySchema(trPr, TRPR_CHILD_ORDER);
        for (const cell of elementChildren(row).filter((c) => nameOf(c) === 'tc')) for (const inner of elementChildren(cell)) visit(inner);
      }
    } else if (name === 'sdt') {
      const inner = elementChildren(el).find((c) => nameOf(c) === 'sdtContent');
      if (inner) for (const child of elementChildren(inner)) visit(child);
    }
  };
  visit(block);
  return ids;
}

/** Deleted text is stored as w:delText and w:delInstrText. Moved-away text is not: Word keeps it in w:t. */
function toDeletedText(root: Element): void {
  const doc = root.ownerDocument!;
  for (const [from, to] of [['t', 'delText'], ['instrText', 'delInstrText']] as const) {
    for (const old of Array.from(root.getElementsByTagNameNS(WORD_NS, from))) {
      const next = createWordElement(doc, `w:${to}`);
      for (const attr of Array.from(old.attributes)) next.setAttributeNS(attr.namespaceURI, attr.name, attr.value);
      while (old.firstChild) next.appendChild(old.firstChild);
      old.parentNode!.replaceChild(next, old);
    }
  }
}

/**
 * Mark a paragraph as one side of a tracked move, as Word writes it: its runs in w:moveFrom or w:moveTo with the text
 * left in w:t on both sides (Word refuses a file whose moved-away text is w:delText as corrupted), and its paragraph
 * mark moved. The range markers are added once for the whole block by `addMoveRange`. Returns the revision ids it made.
 */
export function markMovedContent(paragraph: Element, side: 'moveFrom' | 'moveTo', ctx: RevisionContext): number[] {
  const ids: number[] = [];
  wrapRunsInInsertion(paragraph, ctx, ids, side);
  const markId = ctx.next();
  ids.push(markId);
  markParagraphMark(paragraph, side, markId, ctx.author, ctx.date);
  return ids;
}

/**
 * Put one move range named `name` around a block of moved paragraphs that are already in the document, as Word does
 * for a cut and paste of several paragraphs: the start after the properties of the first paragraph, the end after the
 * last paragraph, so that the range takes in every paragraph mark. With the end inside a paragraph Word reads that
 * paragraph's mark as a plain deletion or insertion.
 */
export function addMoveRange(first: Element, last: Element, side: 'moveFrom' | 'moveTo', name: string, ctx: RevisionContext): void {
  const parent = last.parentNode;
  if (!parent) throw new Error('addMoveRange: the paragraphs must be in the document, so that the range can end after the last one.');
  const doc = first.ownerDocument!;
  const rangeId = ctx.next();
  const start = createWordElement(doc, `w:${side}RangeStart`);
  stampRevision(start, rangeId, ctx.author, ctx.date);
  start.setAttributeNS(WORD_NS, 'w:name', name);
  const end = createWordElement(doc, `w:${side}RangeEnd`);
  end.setAttributeNS(WORD_NS, 'w:id', String(rangeId));
  const pPr = elementChildren(first).find((c) => nameOf(c) === 'pPr');
  first.insertBefore(start, pPr ? pPr.nextSibling : first.firstChild);
  parent.insertBefore(end, last.nextSibling);
}

/**
 * Wrap new inline elements that sit next to each other in one paragraph as an insertion: runs and math go inside
 * w:ins; a link or another run container keeps its place and its runs are wrapped.
 */
export function trackInsertedRuns(elements: Element[], ctx: RevisionContext): number[] {
  const ids: number[] = [];
  if (!elements.length) return ids;
  const doc = elements[0].ownerDocument!;
  let group: Element | null = null;
  for (const el of elements) {
    const name = nameOf(el);
    const wrappable = (isW(el) && name === 'r') || (el.namespaceURI === M_NS && (name === 'oMath' || name === 'oMathPara'));
    if (!wrappable) {
      group = null;
      if (isW(el) && RUN_CONTAINERS.has(name)) wrapRunsInInsertion(el, ctx, ids);
      continue;
    }
    if (!group) {
      group = newMark(doc, 'ins', ctx, ids);
      el.parentNode!.insertBefore(group, el);
    }
    group.appendChild(el);
  }
  return ids;
}

/**
 * Mark runs and equations that are next to each other as deleted; a link or another run container keeps its place and
 * its runs are wrapped. Text that is still a pending insertion gets the deletion inside the insertion.
 */
export function trackDeletedRuns(elements: Element[], ctx: RevisionContext): number[] {
  const ids: number[] = [];
  let group: Element | null = null;
  const marked: Element[] = [];
  for (const el of elements) {
    const name = nameOf(el);
    const wrappable = (isW(el) && name === 'r') || (el.namespaceURI === M_NS && (name === 'oMath' || name === 'oMathPara'));
    if (!wrappable) {
      group = null;
      if (isW(el) && (RUN_CONTAINERS.has(name) || name === 'ins')) {
        wrapRunsInInsertion(el, ctx, ids, 'del');
        marked.push(el);
      }
      continue;
    }
    if (!group) {
      group = newMark(el.ownerDocument!, 'del', ctx, ids);
      el.parentNode!.insertBefore(group, el);
      marked.push(group);
    }
    group.appendChild(el);
  }
  for (const el of marked) toDeletedText(el);
  return ids;
}

/**
 * Record the deletion of one drawing as Word does: the drawing gets a run of its own and that run goes inside
 * w:del; the drawing stays in the run. Returns the revision id.
 */
export function trackDeletedDrawing(drawingOrWrapper: Element, ctx: RevisionContext): number {
  const doc = drawingOrWrapper.ownerDocument!;
  const run = drawingOrWrapper.parentNode as Element;
  let own = run;
  const holdsMore = Array.from(run.childNodes).some((n) => n.nodeType === 1 && (n as Element).nodeName !== 'w:rPr' && n !== drawingOrWrapper);
  if (holdsMore) {
    own = createWordElement(doc, 'w:r');
    const props = Array.from(run.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).nodeName === 'w:rPr');
    if (props) own.appendChild(props.cloneNode(true));
    own.appendChild(drawingOrWrapper);
    run.parentNode!.insertBefore(own, run.nextSibling);
  }
  const ids: number[] = [];
  const del = newMark(doc, 'del', ctx, ids);
  own.parentNode!.insertBefore(del, own);
  del.appendChild(own);
  return ids[0];
}

/**
 * Mark an existing block (a paragraph, a table, a content control around blocks) as deleted: the runs of every
 * paragraph in `w:del` with their text kept as deleted text, every paragraph mark deleted, every row of a table deleted.
 * Rejecting brings the block back whole. Returns the revision ids it made.
 */
export function trackDeletedBlock(block: Element, ctx: RevisionContext): number[] {
  const ids: number[] = [];
  const visit = (el: Element): void => {
    const name = nameOf(el);
    if (!isW(el)) return;
    if (name === 'p') {
      wrapRunsInInsertion(el, ctx, ids, 'del');
      toDeletedText(el);
      const id = ctx.next();
      ids.push(id);
      markParagraphMark(el, 'del', id, ctx.author, ctx.date);
    } else if (name === 'tbl') {
      for (const row of elementChildren(el).filter((c) => nameOf(c) === 'tr')) {
        const doc = row.ownerDocument!;
        let trPr = elementChildren(row).find((c) => nameOf(c) === 'trPr');
        if (!trPr) {
          trPr = createWordElement(doc, 'w:trPr');
          const after = elementChildren(row).find((c) => nameOf(c) === 'tblPrEx');
          row.insertBefore(trPr, after ? after.nextSibling : row.firstChild);
        }
        trPr.appendChild(newMark(doc, 'del', ctx, ids));
        sortChildrenBySchema(trPr, TRPR_CHILD_ORDER);
        for (const cell of elementChildren(row).filter((c) => nameOf(c) === 'tc')) for (const inner of elementChildren(cell)) visit(inner);
      }
    } else if (name === 'sdt') {
      const inner = elementChildren(el).find((c) => nameOf(c) === 'sdtContent');
      if (inner) for (const child of elementChildren(inner)) visit(child);
    }
  };
  visit(block);
  return ids;
}

/**
 * Mark the content of a paragraph (runs and math, not the paragraph mark) as deleted, keeping the content in place with its
 * text stored as deleted text. Returns the revision ids it made.
 */
export function trackDeletedContent(paragraph: Element, ctx: RevisionContext): number[] {
  const ids: number[] = [];
  wrapRunsInInsertion(paragraph, ctx, ids, 'del');
  toDeletedText(paragraph);
  return ids;
}

function ensureTrPr(row: Element): Element {
  let trPr = elementChildren(row).find((c) => nameOf(c) === 'trPr');
  if (!trPr) {
    trPr = createWordElement(row.ownerDocument!, 'w:trPr');
    const after = elementChildren(row).find((c) => nameOf(c) === 'tblPrEx');
    row.insertBefore(trPr, after ? after.nextSibling : row.firstChild);
  }
  return trPr;
}

/** A new table row: the row mark inserted, and the content of every cell inserted. Returns the revision ids. */
export function trackInsertedRow(row: Element, ctx: RevisionContext): number[] {
  const ids: number[] = [];
  const trPr = ensureTrPr(row);
  trPr.appendChild(newMark(row.ownerDocument!, 'ins', ctx, ids));
  sortChildrenBySchema(trPr, TRPR_CHILD_ORDER);
  for (const cell of elementChildren(row).filter((c) => nameOf(c) === 'tc')) for (const inner of elementChildren(cell)) ids.push(...trackInsertedBlock(inner, ctx));
  return ids;
}

/** A table row that goes: the row mark deleted, and the content of every cell deleted. Returns the revision ids. */
export function trackDeletedRow(row: Element, ctx: RevisionContext): number[] {
  const ids: number[] = [];
  const trPr = ensureTrPr(row);
  trPr.appendChild(newMark(row.ownerDocument!, 'del', ctx, ids));
  sortChildrenBySchema(trPr, TRPR_CHILD_ORDER);
  for (const cell of elementChildren(row).filter((c) => nameOf(c) === 'tc')) for (const inner of elementChildren(cell)) ids.push(...trackDeletedBlock(inner, ctx));
  return ids;
}

function ensureTcPr(cell: Element): Element {
  let tcPr = elementChildren(cell).find((c) => nameOf(c) === 'tcPr');
  if (!tcPr) {
    tcPr = createWordElement(cell.ownerDocument!, 'w:tcPr');
    cell.insertBefore(tcPr, cell.firstChild);
  }
  return tcPr;
}

/** A cell added as part of a new column: its cell mark is `w:cellIns`. Returns the revision id. */
export function trackInsertedCell(cell: Element, ctx: RevisionContext): number {
  const ids: number[] = [];
  const tcPr = ensureTcPr(cell);
  tcPr.appendChild(newMark(cell.ownerDocument!, 'cellIns', ctx, ids));
  sortChildrenBySchema(tcPr, TCPR_CHILD_ORDER);
  return ids[0];
}

/**
 * A cell that goes with a deleted column: its cell mark is `w:cellDel` and its text is deleted. The paragraph marks are
 * not marked: Word hangs on a deleted cell whose paragraph mark is deleted. Returns the revision ids.
 */
export function trackDeletedCell(cell: Element, ctx: RevisionContext): number[] {
  const ids: number[] = [];
  const tcPr = ensureTcPr(cell);
  tcPr.appendChild(newMark(cell.ownerDocument!, 'cellDel', ctx, ids));
  sortChildrenBySchema(tcPr, TCPR_CHILD_ORDER);
  for (const p of elementChildren(cell).filter((c) => nameOf(c) === 'p')) {
    wrapRunsInInsertion(p, ctx, ids, 'del');
    toDeletedText(p);
  }
  return ids;
}

/** A copy of a row must not repeat the ids of the revisions inside the row it was copied from. */
const REVISION_TAGS = new Set(['ins', 'del', 'moveFrom', 'moveTo', 'moveFromRangeStart', 'moveToRangeStart', 'rPrChange', 'pPrChange', 'tcPrChange', 'trPrChange', 'tblPrChange', 'cellIns', 'cellDel', 'cellMerge', 'numberingChange']);
export function renumberRevisions(root: Element, ctx: RevisionContext): void {
  for (const el of Array.from(root.getElementsByTagNameNS(WORD_NS, '*'))) {
    if (REVISION_TAGS.has(nameOf(el)) && (el.hasAttributeNS(WORD_NS, 'id') || el.hasAttribute('w:id'))) el.setAttributeNS(WORD_NS, 'w:id', String(ctx.next()));
  }
}

