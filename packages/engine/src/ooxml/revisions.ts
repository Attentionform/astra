import { REVISION_TAGS, countRevisionElements } from './revision-ids';
import { TCPR_CHILD_ORDER, sortChildrenBySchema } from './schema-order';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REVISION_NAMES = new Set<string>(REVISION_TAGS);

export interface UnresolvedRevision {
  kind: string;
  count: number;
  reason: string;
  part: string;
  nodeId?: string;
  /** The element's `w:id`, when it has one. Lets a caller tell this revision from another of the same kind in the same part. */
  revisionId?: string;
}

export interface RevisionResolution {
  resolved: number;
  resolvedIds: number[];
  byKind: Record<string, number>;
  unresolved: UnresolvedRevision[];
  removedNodeIds?: string[];
  idsMayHaveChanged?: boolean;
  /** Bookmarks removed together with a paragraph whose deletion or move was resolved. */
  removedBookmarks?: string[];
  /** Comment ids whose anchors were removed with such a paragraph; the caller deletes the comments themselves. */
  removedComments?: number[];
  /** Links that still point at a removed bookmark, as Word leaves a stale table-of-contents entry. */
  staleLinks?: { bookmark: string; count: number }[];
}

export interface RevisionSelector { ids?: number[]; author?: string; nodeId?: string }
export interface RevisionEntry {
  id: number | null;
  kind: string;
  author: string;
  date: string;
  part: string;
  nodeId?: string;
  group?: string;
  text: string;
  textLength: number;
}

export function listRevisions(parts: readonly {part: string; document: Document; nodeIdOf?: (element: Element) => string | undefined}[], options: {offset?: number; limit?: number} = {}): {revisions: RevisionEntry[]; total: number; nextOffset?: number} {
  const all: RevisionEntry[] = [];
  for (const {part, document, nodeIdOf} of parts) {
    const moves = findMoveGroups(document);
    for (const element of Array.from(document.getElementsByTagName('*'))) {
      if (element.namespaceURI !== W_NS || !REVISION_NAMES.has(element.localName)) continue;
      const value = element.getAttributeNS(W_NS, 'id');
      const fullText = element.textContent ?? '';
      const entry: RevisionEntry = {
        id: value && /^\d+$/.test(value) ? Number(value) : null,
        kind: element.localName,
        author: element.getAttributeNS(W_NS, 'author') ?? '',
        date: element.getAttributeNS(W_NS, 'date') ?? '',
        part,
        text: fullText.slice(0,60),
        textLength: fullText.length,
      };
      const nodeId = nodeIdOf?.(element);
      if (nodeId) entry.nodeId = nodeId;
      const group = moves.get(element);
      if (group) entry.group = group.name;
      all.push(entry);
    }
  }
  const offset = Math.max(0, options.offset ?? 0);
  const limit = Math.max(0, Math.min(50, options.limit ?? 50));
  const nextOffset = offset + limit < all.length ? offset + limit : undefined;
  return {revisions:all.slice(offset,offset+limit), total:all.length, ...(nextOffset !== undefined ? {nextOffset} : {})};
}

export function readRevision(parts: readonly {part: string; document: Document; nodeIdOf?: (element: Element) => string | undefined}[], id: number): {group: (RevisionEntry & {fullText: string})[]; ambiguous: boolean} {
  const group: (RevisionEntry & {fullText: string})[] = [];
  const moveKeys = new Set<string>();
  for (const part of parts) {
    const moves = findMoveGroups(part.document);
    for (const element of Array.from(part.document.getElementsByTagName('*'))) {
      if (element.namespaceURI !== W_NS || !REVISION_NAMES.has(element.localName) || element.getAttributeNS(W_NS, 'id') !== String(id)) continue;
      const fullText = element.textContent ?? '';
      const move = moves.get(element);
      group.push({
        id, kind:element.localName,
        author:element.getAttributeNS(W_NS, 'author') ?? '',
        date:element.getAttributeNS(W_NS, 'date') ?? '',
        part:part.part,
        ...(part.nodeIdOf?.(element) ? {nodeId:part.nodeIdOf(element)} : {}),
        ...(move ? {group:move.name} : {}),
        text:fullText.slice(0,60), textLength:fullText.length, fullText,
      });
      if (move) moveKeys.add(`${part.part}:${move.name}`);
    }
  }
  return {group, ambiguous:group.length > 1 && (
    group.length !== 2 || moveKeys.size !== 1 ||
    !group.some(entry => entry.kind === 'moveFrom') || !group.some(entry => entry.kind === 'moveTo')
  )};
}

/** A selected side of a move always brings its counterpart into the transaction. */
export function expandMoveSelection(document: Document, selected: Set<Element>): void {
  const groups = findMoveGroups(document);
  for (const element of [...selected]) {
    const group = groups.get(element);
    if (group) for (const member of group.members) selected.add(member);
  }
}

/**
 * The cells of one column change are one change. Choosing one cell mark brings in the marks of the same kind in the
 * same table that start in the same grid column and share author and date. Word writes the date to the minute, so
 * author and date alone never group; the table and the column must match too.
 */
export function expandCellSelection(document: Document, selected: Set<Element>): void {
  const kinds = new Set(['cellIns', 'cellDel', 'cellMerge']);
  const marks = Array.from(document.getElementsByTagName('*')).filter(el => el.namespaceURI === W_NS && kinds.has(el.localName));
  if (!marks.some(el => selected.has(el))) return;
  const owner = (mark: Element): { tc: Element; table: Element; col: number } | null => {
    const tc = mark.parentNode?.parentNode as Element | undefined;
    if (!tc || local(tc) !== 'tc') return null;
    let node: Node | null = tc.parentNode;
    while (node && local(node) !== 'tr') node = node.parentNode;
    let table: Node | null = node;
    while (table && local(table) !== 'tbl') table = table.parentNode;
    if (!node || !table) return null;
    const place = rowPlaces(node as Element).find(item => item.tc === tc);
    return place ? { tc, table: table as Element, col: place.col } : null;
  };
  const stamp = (el: Element) => `${el.localName}|${el.getAttributeNS(W_NS, 'author')}|${el.getAttributeNS(W_NS, 'date')}`;
  const found = new Map<Element, { table: Element; col: number }>();
  for (const mark of marks) {
    const info = owner(mark);
    if (info) found.set(mark, info);
  }
  for (const mark of [...selected]) {
    const info = found.get(mark);
    if (!info) continue;
    for (const [other, there] of found) {
      if (there.table === info.table && there.col === info.col && stamp(other) === stamp(mark)) selected.add(other);
    }
  }
}

/**
 * The rows of one replacement (the old rows deleted, the new rows inserted) are one change. ASTra links them with one
 * `w:rsidTr` value on every row of the change; choosing one row mark brings in the others with the same link, table and
 * author. Without the link, which Word may drop, each row resolves on its own.
 */
export function expandRowSelection(document: Document, selected: Set<Element>): void {
  const marks = Array.from(document.getElementsByTagName('*')).filter(
    el => el.namespaceURI === W_NS && (el.localName === 'ins' || el.localName === 'del') && local(el.parentNode) === 'trPr'
  );
  if (!marks.some(el => selected.has(el))) return;
  const info = (mark: Element): { table: Element; link: string; author: string } | null => {
    const row = mark.parentNode?.parentNode as Element | undefined;
    const link = row?.getAttributeNS(W_NS, 'rsidTr') ?? '';
    let table: Node | null = row?.parentNode ?? null;
    while (table && local(table) !== 'tbl') table = table.parentNode;
    return row && link && table ? { table: table as Element, link, author: mark.getAttributeNS(W_NS, 'author') ?? '' } : null;
  };
  const found = new Map<Element, NonNullable<ReturnType<typeof info>>>();
  for (const mark of marks) {
    const got = info(mark);
    if (got) found.set(mark, got);
  }
  for (const mark of [...selected]) {
    const mine = found.get(mark);
    if (!mine) continue;
    for (const [other, there] of found) {
      if (there.table === mine.table && there.link === mine.link && there.author === mine.author) selected.add(other);
    }
  }
}

/**
 * A row mark or a cell mark and the revisions of the same change inside it are one change. Choosing the mark of an
 * inserted row brings in the insertions inside the row that the same author made at the same time (runs and paragraph
 * marks); choosing the mark of a deleted row or cell brings in the deletions. Run it after the row and cell groups are
 * expanded.
 */
export function expandContainedSelection(document: Document, selected: Set<Element>): void {
  const stamp = (el: Element) => `${el.getAttributeNS(W_NS, 'author')}|${el.getAttributeNS(W_NS, 'date')}`;
  for (const mark of [...selected]) {
    let container: Element | null = null;
    let name = '';
    if ((mark.localName === 'ins' || mark.localName === 'del') && local(mark.parentNode) === 'trPr') {
      container = mark.parentNode!.parentNode as Element;
      name = mark.localName;
    } else if ((mark.localName === 'cellIns' || mark.localName === 'cellDel') && local(mark.parentNode) === 'tcPr') {
      container = mark.parentNode!.parentNode as Element;
      name = mark.localName === 'cellIns' ? 'ins' : 'del';
    }
    if (!container || mark.namespaceURI !== W_NS) continue;
    const mine = stamp(mark);
    for (const inner of Array.from(container.getElementsByTagNameNS(W_NS, name))) {
      if (inner !== mark && stamp(inner) === mine) selected.add(inner);
    }
  }
}

const children = (element: Element): Element[] =>
  Array.from(element.childNodes).filter((node): node is Element => node.nodeType === 1);
const local = (node: Node | null): string => node && node.nodeType === 1 ? (node as Element).localName : '';
/** The revision mark of a paragraph: w:ins, w:del, w:moveFrom or w:moveTo in w:pPr/w:rPr. */
const isParagraphMark = (el: Element): boolean => local(el.parentNode) === 'rPr' && local(el.parentNode!.parentNode) === 'pPr';

function unwrap(element: Element): void {
  const parent = element.parentNode;
  if (!parent) return;
  while (element.firstChild) parent.insertBefore(element.firstChild, element);
  parent.removeChild(element);
}

function restoreDeletedText(element: Element): void {
  for (const [oldName, newName] of [['delText', 't'], ['delInstrText', 'instrText']]) {
    for (const old of Array.from(element.getElementsByTagNameNS(W_NS, oldName))) {
      const replacement = element.ownerDocument!.createElementNS(W_NS, `w:${newName}`);
      for (const attr of Array.from(old.attributes)) replacement.setAttributeNS(attr.namespaceURI, attr.name, attr.value);
      while (old.firstChild) replacement.appendChild(old.firstChild);
      old.parentNode!.replaceChild(replacement, old);
    }
  }
}

function mergeParagraphMark(marker: Element): boolean {
  const paragraph = marker.parentNode?.parentNode?.parentNode as Element | undefined;
  if (!paragraph || local(paragraph) !== 'p') return false;
  let sibling: Node | null = paragraph.nextSibling;
  while (sibling && sibling.nodeType !== 1) sibling = sibling.nextSibling;
  if (!sibling || local(sibling) !== 'p') return false;
  const next = sibling as Element;
  const zeroWidth = new Set(['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd', 'commentReference', 'proofErr']);
  const plain = (p: Element): boolean => children(p).every(el => {
    if (el.localName === 'pPr' || zeroWidth.has(el.localName)) return true;
    return el.localName === 'r' && children(el).every(child => ['rPr', 't', 'tab', 'br', 'lastRenderedPageBreak', 'noBreakHyphen', 'softHyphen'].includes(child.localName));
  });
  if (!plain(paragraph) || !plain(next)) return false;
  // A paragraph with no text left is a whole-paragraph deletion. The block pass owns it, because Word
  // removes its bookmarks and comments instead of carrying them into the next paragraph.
  const live = children(paragraph).some(el => el.localName !== 'pPr' && !zeroWidth.has(el.localName));
  if (!live && children(paragraph).some(el => el.localName !== 'pPr')) return false;
  const nextPr = children(next).find(el => el.localName === 'pPr');
  const anchor = nextPr ? nextPr.nextSibling : next.firstChild;
  for (const child of children(paragraph)) if (child.localName !== 'pPr') next.insertBefore(child, anchor);
  paragraph.parentNode!.removeChild(paragraph);
  return true;
}

/**
 * Field characters that lost their partner when a revision was resolved. Word writes the begin and the end of an
 * inserted field inside the insertion but not its separator, so rejecting the insertion leaves a bare separator.
 * Such fragments are removed with the run that holds them (and the field code that follows an orphaned begin).
 * A fragment that is itself inside a revision stays: it belongs to a revision that is not resolved yet.
 */
function repairFieldFragments(doc: Document): boolean {
  const chars = Array.from(doc.getElementsByTagNameNS(W_NS, 'fldChar'));
  const open: { el: Element; separated: boolean }[] = [];
  const orphans: Element[] = [];
  for (const el of chars) {
    const type = el.getAttributeNS(W_NS, 'fldCharType');
    if (type === 'begin') open.push({ el, separated: false });
    else if (type === 'separate') {
      const top = open[open.length - 1];
      if (!top || top.separated) orphans.push(el);
      else top.separated = true;
    } else if (type === 'end') {
      if (!open.length) orphans.push(el);
      else open.pop();
    }
  }
  for (const item of open) orphans.push(item.el);
  let removed = false;
  for (const el of orphans) {
    const run = el.parentNode as Element | null;
    if (!run || local(run) !== 'r' || !run.parentNode) continue;
    if (isInside(run, 'ins') || isInside(run, 'del') || isInside(run, 'moveFrom') || isInside(run, 'moveTo')) continue;
    if (el.getAttributeNS(W_NS, 'fldCharType') === 'begin') {
      // The field code that belongs to a begin without an end goes with it.
      for (let next: Node | null = run.nextSibling; next; ) {
        const after: Node | null = next.nextSibling;
        if (next.nodeType === 1 && local(next) === 'r' && children(next as Element).every(part => part.localName === 'rPr' || part.localName === 'instrText')) run.parentNode.removeChild(next);
        else if (next.nodeType === 1) break;
        next = after;
      }
    }
    run.parentNode.removeChild(run);
    removed = true;
  }
  return removed;
}

/**
 * Word writes a table of contents inserted at the end as inserted content in a last paragraph plus a deleted mark before
 * it. When the insertion is rejected nothing is left in that last paragraph, and Word does not keep it.
 */
function dropEmptiedLastParagraph(paragraph: Element, emptied: ReadonlySet<Element>): void {
  let next: Node | null = paragraph.nextSibling;
  while (next && next.nodeType !== 1) next = next.nextSibling;
  if (!next || local(next) !== 'p' || !emptied.has(next as Element)) return;
  if (!children(next as Element).every(el => el.localName === 'pPr')) return;
  let after: Node | null = next.nextSibling;
  while (after && after.nodeType !== 1) after = after.nextSibling;
  if (after && local(after) !== 'sectPr') return;
  next.parentNode!.removeChild(next);
}

interface MoveGroup { name: string; members: Element[]; marks: Element[]; markers: Element[]; valid: boolean }
function findMoveGroups(doc: Document): Map<Element, MoveGroup> {
  const groups = new Map<string, MoveGroup>();
  const open = new Map<string, { name: string; start: Element }>();
  const associated = new Map<Element, MoveGroup>();
  for (const el of Array.from(doc.getElementsByTagName('*'))) {
    if (el.namespaceURI !== W_NS) continue;
    const tag = el.localName;
    if (tag === 'moveFromRangeStart' || tag === 'moveToRangeStart') {
      const side = tag === 'moveFromRangeStart' ? 'from' : 'to';
      const id = el.getAttributeNS(W_NS, 'id');
      const name = el.getAttributeNS(W_NS, 'name');
      if (!id || !name) continue;
      const group = groups.get(name) ?? { name, members: [], marks: [], markers: [], valid: true };
      groups.set(name, group);
      const key = `${side}:${id}`;
      if (open.has(key)) group.valid = false;
      open.set(key, { name, start: el });
      group.markers.push(el);
    } else if (tag === 'moveFromRangeEnd' || tag === 'moveToRangeEnd') {
      const side = tag === 'moveFromRangeEnd' ? 'from' : 'to';
      const key = `${side}:${el.getAttributeNS(W_NS, 'id')}`;
      const range = open.get(key);
      if (!range) continue;
      groups.get(range.name)!.markers.push(el);
      open.delete(key);
    } else if ((tag === 'moveFrom' || tag === 'moveTo') && isParagraphMark(el)) {
      // The mark of a moved paragraph comes before the range start inside the same paragraph.
      const paragraph = el.parentNode!.parentNode!.parentNode as Element;
      const startTag = tag === 'moveFrom' ? 'moveFromRangeStart' : 'moveToRangeStart';
      const own = children(paragraph).filter(child => child.localName === startTag && child.namespaceURI === W_NS);
      const sidePrefix = tag === 'moveFrom' ? 'from:' : 'to:';
      const open1 = [...open.entries()].filter(([key]) => key.startsWith(sidePrefix));
      const name = own.length === 1 ? own[0].getAttributeNS(W_NS, 'name') : open1.length === 1 ? open1[0][1].name : null;
      if (!name) continue;
      const group = groups.get(name) ?? { name, members: [], marks: [], markers: [], valid: true };
      groups.set(name, group);
      group.members.push(el);
      group.marks.push(el);
      associated.set(el, group);
    } else if (tag === 'moveFrom' || tag === 'moveTo') {
      const side = tag === 'moveFrom' ? 'from:' : 'to:';
      const ranges = [...open.entries()].filter(([key]) => key.startsWith(side));
      if (ranges.length !== 1) continue;
      const group = groups.get(ranges[0][1].name)!;
      group.members.push(el);
      associated.set(el, group);
    }
  }
  for (const range of open.values()) groups.get(range.name)!.valid = false;
  for (const group of groups.values()) {
    const from = group.members.filter(el => el.localName === 'moveFrom').length;
    const to = group.members.filter(el => el.localName === 'moveTo').length;
    if (!from || !to || group.markers.length !== 4) group.valid = false;
    // Avoid resolving one side before nested revision semantics are known.
    if (group.members.some(member => Array.from(member.getElementsByTagName('*')).some(child => child.namespaceURI === W_NS && REVISION_NAMES.has(child.localName)))) group.valid = false;
  }
  return associated;
}

const PROPERTY_KEEP: Record<string, readonly string[]> = {
  rPr: ['ins', 'del', 'moveFrom', 'moveTo', 'rPrChange'],
  pPr: ['rPr', 'sectPr', 'pPrChange'],
  sectPr: ['headerReference', 'footerReference', 'sectPrChange'],
  tblPr: ['tblPrChange'],
  tblPrEx: ['tblPrExChange'],
  trPr: ['ins', 'del', 'trPrChange'],
  tcPr: ['cellIns', 'cellDel', 'cellMerge', 'tcPrChange'],
};

/** Count revision elements, including unsupported kinds, without changing a document. */
export function countRevisions(documents: readonly Document[]): number {
  let count = 0;
  for (const doc of documents) count += countRevisionElements(doc);
  return count;
}


/** Elements that take no space in a paragraph. */
const ZERO_WIDTH = new Set([
  'bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd', 'proofErr',
  'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd', 'permStart', 'permEnd',
]);

const TEXT_CONTAINERS = new Set(['hyperlink', 'smartTag', 'bdo', 'dir', 'customXml']);

/** True when every child of the paragraph is its properties, a zero-width marker, a run that only carries a comment reference, or one of `wrappers`. */
function onlyWrapped(paragraph: Element, wrappers: readonly string[]): boolean {
  return children(paragraph).every(child => {
    if (child.namespaceURI !== W_NS) return false;
    if (child.localName === 'pPr' || ZERO_WIDTH.has(child.localName) || wrappers.includes(child.localName)) return true;
    // A container that only groups runs (the deleted runs of a deleted paragraph can sit inside a hyperlink, as Word writes them).
    if (TEXT_CONTAINERS.has(child.localName)) return onlyWrapped(child, wrappers);
    return child.localName === 'r' && children(child).every(part => part.localName === 'rPr' || part.localName === 'commentReference');
  });
}

type Anchors =
  | { ok: true; bookmarks: string[]; comments: number[]; spill: { element: Element; block: Element; at: 'start' | 'end' }[] }
  | { ok: false; reason: string };

/**
 * The bookmarks and comment threads anchored in blocks that are about to be removed. Following Word, those
 * that lie wholly inside go with them. A comment that starts, ends or is referenced outside makes the caller
 * keep the blocks and report it. A bookmark that ends outside is refused unless `allowSpill` is set, which
 * is the case for a moved paragraph: Word then carries the start to the next paragraph and the end to the
 * previous one.
 */
function inspectAnchors(blocks: readonly Element[], allowSpill: boolean): Anchors {
  const idOf = (el: Element): string => el.getAttributeNS(W_NS, 'id') ?? '';
  const collect = (tag: string): { el: Element; block: Element }[] =>
    blocks.flatMap(block => Array.from(block.getElementsByTagNameNS(W_NS, tag)).map(el => ({ el, block })));
  const bookmarkStarts = collect('bookmarkStart');
  const bookmarkEnds = collect('bookmarkEnd');
  const startIds = new Set(bookmarkStarts.map(x => idOf(x.el)));
  const endIds = new Set(bookmarkEnds.map(x => idOf(x.el)));
  const spill: { element: Element; block: Element; at: 'start' | 'end' }[] = [];
  const whole: string[] = [];
  for (const { el, block } of bookmarkStarts) {
    if (endIds.has(idOf(el))) whole.push(el.getAttributeNS(W_NS, 'name') ?? '');
    else if (allowSpill) spill.push({ element: el, block, at: 'start' });
    else return { ok: false, reason: 'a bookmark starts or ends outside the paragraph that would be removed' };
  }
  for (const { el, block } of bookmarkEnds) {
    if (startIds.has(idOf(el))) continue;
    if (allowSpill) spill.push({ element: el, block, at: 'end' });
    else return { ok: false, reason: 'a bookmark starts or ends outside the paragraph that would be removed' };
  }
  const cs = new Set(collect('commentRangeStart').map(x => idOf(x.el)));
  const ce = new Set(collect('commentRangeEnd').map(x => idOf(x.el)));
  const cr = new Set(collect('commentReference').map(x => idOf(x.el)));
  const comments = new Set([...cs, ...ce, ...cr]);
  for (const id of comments) if (!cs.has(id) || !ce.has(id) || !cr.has(id) || !/^\d+$/.test(id)) return { ok: false, reason: 'a comment starts, ends or is referenced outside the paragraph that would be removed' };
  return { ok: true, bookmarks: whole, comments: [...comments].map(Number), spill };
}

/** A block that may be removed from its parent without leaving the parent without content. */
function removable(block: Element): string | null {
  const parent = block.parentNode as Element | null;
  if (!parent) return 'the paragraph has no parent';
  const siblings = children(parent).filter(el => el !== block && ['p', 'tbl', 'sdt'].includes(el.localName));
  if (!siblings.length && ['tc', 'body'].includes(local(parent))) return 'it is the only block of its container';
  return null;
}

/** Remove a paragraph mark element and the property containers it leaves empty. */
function dropMark(mark: Element): void {
  const rPr = mark.parentNode as Element;
  rPr.removeChild(mark);
  if (!children(rPr).length && rPr.parentNode) {
    const pPr = rPr.parentNode as Element;
    pPr.removeChild(rPr);
    if (!children(pPr).length && pPr.parentNode) pPr.parentNode.removeChild(pPr);
  }
}

interface BlockContext {
  mode: 'accept' | 'reject';
  options: { selected?: ReadonlySet<Element>; commentsOk?: (ids: number[]) => boolean };
  /** Revision elements the generic pass must leave alone, with the reason. */
  refused: Map<Element, string>;
  noteResolved: (el: Element) => void;
  bookmarks: Set<string>;
  comments: Set<number>;
}

const revisionElementsIn = (root: Element): Element[] =>
  Array.from(root.getElementsByTagName('*')).filter(el => el.namespaceURI === W_NS && REVISION_NAMES.has(el.localName));

const allSelected = (ctx: BlockContext, elements: readonly Element[]): boolean =>
  !ctx.options.selected || elements.every(el => ctx.options.selected!.has(el));

function refuse(ctx: BlockContext, elements: readonly Element[], reason: string): void {
  for (const el of elements) ctx.refused.set(el, reason);
}

/** The nearest paragraph before or after a block, skipping markers that go with it and blocks that are removed too. */
function neighbourParagraph(block: Element, step: 'previousSibling' | 'nextSibling', gone: ReadonlySet<Element>): Element | null {
  for (let n: Node | null = block[step]; n; n = n[step]) {
    if (n.nodeType !== 1) continue;
    const el = n as Element;
    if (gone.has(el)) continue;
    return local(el) === 'p' ? el : null;
  }
  return null;
}

/** Check anchors and removability for blocks that will be removed. Returns a reason, or null when they may go. */
function checkRemoval(ctx: BlockContext, blocks: readonly Element[], moved?: ReadonlySet<Element>): string | null {
  for (const block of blocks) {
    const why = removable(block);
    if (why) return why;
  }
  const anchors = inspectAnchors(blocks, !!moved);
  if (!anchors.ok) return anchors.reason;
  const gone = new Set<Element>([...blocks, ...(moved ?? [])]);
  for (const item of anchors.spill) {
    if (!neighbourParagraph(item.block, item.at === 'start' ? 'nextSibling' : 'previousSibling', gone))
      return 'a bookmark that ends outside the moved paragraph has no neighbouring paragraph to take it';
  }
  if (anchors.comments.length && ctx.options.commentsOk && !ctx.options.commentsOk(anchors.comments)) return 'a comment thread anchored here is also anchored outside the paragraph that would be removed';
  return null;
}

function commitRemoval(ctx: BlockContext, blocks: readonly Element[], moved?: ReadonlySet<Element>): void {
  const anchors = inspectAnchors(blocks, !!moved);
  const gone = new Set<Element>([...blocks, ...(moved ?? [])]);
  if (anchors.ok) {
    for (const name of anchors.bookmarks) ctx.bookmarks.add(name);
    for (const id of anchors.comments) ctx.comments.add(id);
    for (const item of anchors.spill) {
      const target = neighbourParagraph(item.block, item.at === 'start' ? 'nextSibling' : 'previousSibling', gone);
      if (!target) continue;
      if (item.at === 'start') target.insertBefore(item.element, children(target).find(el => el.localName !== 'pPr') ?? null);
      else target.appendChild(item.element);
    }
  }
  const emptied = new Set<Element>();
  for (const block of blocks) {
    const parent = block.parentNode as Element | null;
    if (parent && local(parent) === 'sdtContent') emptied.add(parent);
    parent?.removeChild(block);
  }
  // A content control that held only the removed blocks goes with them (a rejected table of contents leaves no empty control).
  for (const content of emptied) {
    if (children(content).some(el => ['p', 'tbl', 'sdt'].includes(el.localName))) continue;
    const sdt = content.parentNode as Element | null;
    if (sdt && local(sdt) === 'sdt' && sdt.parentNode && !removable(sdt)) sdt.parentNode.removeChild(sdt);
  }
}

/** Reject of a table of contents (or any block) that Word inserted inside a pair of customXmlIns range markers. */
function resolveInsertedSdt(doc: Document, ctx: BlockContext): void {
  if (ctx.mode !== 'reject') return;
  for (const sdt of Array.from(doc.getElementsByTagNameNS(W_NS, 'sdt'))) {
    if (!sdt.parentNode) continue;
    const siblingElement = (node: Node | null, step: 'previousSibling' | 'nextSibling'): Element | null => {
      for (let n = node?.[step] ?? null; n; n = n[step]) if (n.nodeType === 1) return n as Element;
      return null;
    };
    const before = siblingElement(sdt, 'previousSibling');
    const after = siblingElement(sdt, 'nextSibling');
    const content = children(sdt).find(el => el.localName === 'sdtContent');
    if (!before || !after || !content || before.localName !== 'customXmlInsRangeStart' || after.localName !== 'customXmlInsRangeEnd') continue;
    const inside = children(content);
    const first = inside[0];
    const last = inside[inside.length - 1];
    const id = (el: Element) => el.getAttributeNS(W_NS, 'id');
    if (!first || !last || first.localName !== 'customXmlInsRangeEnd' || last.localName !== 'customXmlInsRangeStart' || id(first) !== id(before) || id(last) !== id(after)) continue;
    const revisions = revisionElementsIn(sdt);
    const all = [before, after, ...revisions];
    if (!allSelected(ctx, all)) continue;
    const reason = revisions.some(el => !['ins', 'customXmlInsRangeStart', 'customXmlInsRangeEnd'].includes(el.localName))
      ? 'the inserted block holds other revisions'
      : checkRemoval(ctx, [sdt]);
    if (reason) { refuse(ctx, all, reason); continue; }
    commitRemoval(ctx, [sdt]);
    before.parentNode?.removeChild(before);
    after.parentNode?.removeChild(after);
    for (const el of all) ctx.noteResolved(el);
  }
}

/** Whole-paragraph moves: the destination stays once, the source goes, every mark and range marker is removed. */
function resolveParagraphMoves(doc: Document, groups: Map<Element, MoveGroup>, ctx: BlockContext): void {
  for (const group of new Set(groups.values())) {
    if (!group.marks.length || !group.valid) continue;
    if (!allSelected(ctx, group.members)) continue;
    const sideOf = (el: Element) => el.localName;
    const marked = new Map<Element, Element>();
    for (const mark of group.marks) marked.set(mark.parentNode!.parentNode!.parentNode as Element, mark);
    const wrappers = group.members.filter(el => !group.marks.includes(el));
    const problem = wrappers.some(w => !marked.has(w.parentNode as Element) || sideOf(marked.get(w.parentNode as Element)!) !== sideOf(w))
      || [...marked].some(([paragraph, mark]) => !onlyWrapped(paragraph, [sideOf(mark)]))
      ? 'only part of the paragraphs is moved (a partial move)' : null;
    if (problem) { refuse(ctx, group.members, problem); continue; }
    const keep = ctx.mode === 'accept' ? 'moveTo' : 'moveFrom';
    const drop = [...marked].filter(([, mark]) => sideOf(mark) !== keep).map(([paragraph]) => paragraph);
    const goneMarkers = new Set(group.markers);
    const reason = checkRemoval(ctx, drop, goneMarkers);
    if (reason) { refuse(ctx, group.members, reason); continue; }
    for (const [paragraph, mark] of marked) {
      if (sideOf(mark) !== keep) continue;
      dropMark(mark);
      for (const wrapper of wrappers.filter(w => w.parentNode === paragraph)) {
        if (keep === 'moveFrom') restoreDeletedText(wrapper);
        unwrap(wrapper);
      }
    }
    commitRemoval(ctx, drop, goneMarkers);
    for (const marker of group.markers) marker.parentNode?.removeChild(marker);
    for (const el of group.members) ctx.noteResolved(el);
  }
}

const ROW_WRAPPERS = new Set(['sdt', 'sdtContent', 'customXml']);

/** The elements named `name` below `parent`, looking through content controls and custom XML, not into other elements. */
function throughWrappers(parent: Element, name: string): Element[] {
  return children(parent).flatMap(el => (el.namespaceURI === W_NS && el.localName === name ? [el] : el.namespaceURI === W_NS && ROW_WRAPPERS.has(el.localName) ? throughWrappers(el, name) : []));
}

/** Where each cell of a row sits in the grid: first grid column and span. */
function rowPlaces(row: Element): { tc: Element; col: number; span: number }[] {
  const properties = children(row).find(el => el.localName === 'trPr');
  const before = properties && children(properties).find(el => el.localName === 'gridBefore');
  let col = before ? Number(before.getAttributeNS(W_NS, 'val')) || 0 : 0;
  return throughWrappers(row, 'tc').map(tc => {
    const tcPr = children(tc).find(el => el.localName === 'tcPr');
    const span = tcPr && children(tcPr).find(el => el.localName === 'gridSpan');
    const places = { tc, col, span: span ? Number(span.getAttributeNS(W_NS, 'val')) || 1 : 1 };
    col += places.span;
    return places;
  });
}

function verticalMerge(tc: Element): Element | undefined {
  const tcPr = children(tc).find(el => el.localName === 'tcPr');
  return tcPr && children(tcPr).find(el => el.localName === 'vMerge');
}

/** Removes a node, and the content controls it leaves empty. */
function removeWithWrappers(node: Element): void {
  let current: Element = node;
  for (;;) {
    const parent = current.parentNode as Element | null;
    if (!parent) return;
    parent.removeChild(current);
    const content = parent.namespaceURI === W_NS && parent.localName === 'sdtContent';
    if (!content || children(parent).length) return;
    const control = parent.parentNode as Element | null;
    if (!control) return;
    current = control;
  }
}

/** A table must have a row, a cell a paragraph at its end, and the body a paragraph after the last table. */
function repairAfterTableRemoval(parent: Element, at: Node | null): void {
  const isBlockContainer = parent.namespaceURI === W_NS && (parent.localName === 'tc' || parent.localName === 'body');
  if (!isBlockContainer) return;
  const blocks = children(parent).filter(el => ['p', 'tbl', 'sdt'].includes(el.localName));
  const last = blocks[blocks.length - 1];
  if (!blocks.length || last.localName === 'tbl') {
    const paragraph = parent.ownerDocument!.createElementNS(W_NS, parent.prefix ? `${parent.prefix}:p` : 'p');
    const sectPr = parent.localName === 'body' ? children(parent).find(el => el.localName === 'sectPr') : undefined;
    parent.insertBefore(paragraph, sectPr ?? at);
  }
}

/** After a row that started a vertical merge is removed, the row below starts it, and a merge of one row is a plain cell. */
function repairVerticalMerge(removed: { col: number; span: number; restart: boolean }[], below: Element | undefined): void {
  if (!below) return;
  const places = rowPlaces(below);
  for (const gone of removed) {
    if (!gone.restart) continue;
    const place = places.find(p => p.col === gone.col && p.span === gone.span);
    const mark = place && verticalMerge(place.tc);
    if (mark && !mark.getAttributeNS(W_NS, 'val')) mark.setAttributeNS(W_NS, mark.prefix ? `${mark.prefix}:val` : 'val', 'restart');
  }
}

/** A restart that no longer has a continue below it is a plain cell. Runs once every row of the batch is resolved. */
function dropLoneRestarts(table: Element): void {
  const rows = throughWrappers(table, 'tr');
  rows.forEach((row, i) => {
    for (const place of rowPlaces(row)) {
      const mark = verticalMerge(place.tc);
      if (!mark || mark.getAttributeNS(W_NS, 'val') !== 'restart') continue;
      const next = rows[i + 1] && rowPlaces(rows[i + 1]).find(p => p.col === place.col && p.span === place.span);
      const continues = next && verticalMerge(next.tc) && verticalMerge(next.tc)!.getAttributeNS(W_NS, 'val') !== 'restart';
      if (!continues) mark.parentNode!.removeChild(mark);
    }
  });
}

/** The right edge of every grid column, in twips from the left edge of the table. */
function gridEdges(grid: Element): number[] {
  let edge = 0;
  return children(grid).filter(el => el.localName === 'gridCol').map(col => (edge += Number(col.getAttributeNS(W_NS, 'w')) || 0));
}

/**
 * The grid was put back to an earlier one. Cells and empty grid areas that were counted in the old columns are counted
 * again in the restored ones, by where their edges lie, so every row still covers the grid.
 */
/** Rows with a tracked deletion mark when the pass began: their mark may be resolved before the grid change is. */
let rowsPendingDeletion = new WeakSet<Element>();

function respan(table: Element, was: number[], now: number[]): void {
  if (!was.length || !now.length) return;
  // A boundary between columns of the old grid (0 is the left edge) as a boundary of the restored grid.
  const boundary = (index: number): number => {
    if (index <= 0) return 0;
    if (index >= was.length) return now.length;
    let best = 0;
    for (let i = 0; i < now.length; i++) if (Math.abs(now[i] - was[index - 1]) < Math.abs(now[best] - was[index - 1])) best = i;
    return best + 1;
  };
  const name = (el: Element, tag: string) => (el.prefix ? `${el.prefix}:${tag}` : tag);
  for (const row of throughWrappers(table, 'tr')) {
    const properties = children(row).find(el => el.localName === 'trPr');
    // A row that was pending deletion when this pass began was made for the old grid and keeps its cells as they are.
    if (rowsPendingDeletion.has(row)) continue;
    const lead = properties && children(properties).find(el => el.localName === 'gridBefore');
    const tail = properties && children(properties).find(el => el.localName === 'gridAfter');
    const before = lead ? Number(lead.getAttributeNS(W_NS, 'val')) || 0 : 0;
    const places = rowPlaces(row);
    let end = before;
    for (const place of places) {
      const count = Math.max(1, boundary(place.col + place.span) - boundary(place.col));
      end = place.col + place.span;
      let tcPr = children(place.tc).find(el => el.localName === 'tcPr');
      const span = tcPr && children(tcPr).find(el => el.localName === 'gridSpan');
      if (span && count <= 1) tcPr!.removeChild(span);
      else if (span) span.setAttributeNS(W_NS, name(span, 'val'), String(count));
      else if (count > 1) {
        if (!tcPr) {
          tcPr = place.tc.ownerDocument!.createElementNS(W_NS, name(place.tc, 'tcPr'));
          place.tc.insertBefore(tcPr, place.tc.firstChild);
        }
        const made = tcPr.ownerDocument!.createElementNS(W_NS, name(tcPr, 'gridSpan'));
        made.setAttributeNS(W_NS, name(tcPr, 'val'), String(count));
        tcPr.appendChild(made);
        sortChildrenBySchema(tcPr, TCPR_CHILD_ORDER);
      }
    }
    if (lead) {
      const count = boundary(before);
      if (count > 0) lead.setAttributeNS(W_NS, name(lead, 'val'), String(count));
      else properties!.removeChild(lead);
    }
    if (tail) {
      const count = now.length - boundary(end);
      if (count > 0) tail.setAttributeNS(W_NS, name(tail, 'val'), String(count));
      else properties!.removeChild(tail);
    }
  }
}

/**
 * Grid columns that no cell edge uses any more are joined with their neighbour, as Word does after rows or cells of a
 * replaced layout are resolved, so the grid has the columns the rows show.
 */
function tidyGrid(table: Element): void {
  const grid = children(table).find(el => el.localName === 'tblGrid');
  if (!grid) return;
  const cols = children(grid).filter(el => el.localName === 'gridCol');
  if (cols.length < 2) return;
  const widths = cols.map(col => Number(col.getAttributeNS(W_NS, 'w')) || 0);
  const used = new Set<number>([0, cols.length]);
  for (const row of throughWrappers(table, 'tr')) {
    const properties = children(row).find(el => el.localName === 'trPr');
    const lead = properties && children(properties).find(el => el.localName === 'gridBefore');
    const tail = properties && children(properties).find(el => el.localName === 'gridAfter');
    let end = lead ? Number(lead.getAttributeNS(W_NS, 'val')) || 0 : 0;
    if (end) used.add(end);
    for (const place of rowPlaces(row)) {
      used.add(place.col);
      used.add(place.col + place.span);
      end = place.col + place.span;
    }
    if (tail) used.add(end);
  }
  const edges = [...used].filter(edge => edge <= cols.length).sort((a, b) => a - b);
  if (edges.length - 1 === cols.length) return;
  const was = gridEdges(grid);
  const joined = edges.slice(1).map((edge, i) => widths.slice(edges[i], edge).reduce((sum, w) => sum + w, 0));
  const anchor = cols[cols.length - 1].nextSibling;
  for (const col of cols) grid.removeChild(col);
  for (const width of joined) {
    const col = grid.ownerDocument!.createElementNS(W_NS, grid.prefix ? `${grid.prefix}:gridCol` : 'gridCol');
    col.setAttributeNS(W_NS, grid.prefix ? `${grid.prefix}:w` : 'w', String(width));
    grid.insertBefore(col, anchor);
  }
  respan(table, was, gridEdges(grid));
}

/**
 * A row that Word inserted (reject) or deleted (accept) goes as a unit with every revision inside it. A table whose
 * rows all go is removed, as Word does; the row below a deleted start of a vertical merge starts the merge.
 */
function resolveWholeRows(doc: Document, ctx: BlockContext): void {
  const kind = ctx.mode === 'accept' ? 'del' : 'ins';
  const touched = new Set<Element>();
  const rows = Array.from(doc.getElementsByTagNameNS(W_NS, 'tr')).filter(row => {
    const properties = children(row).find(el => el.localName === 'trPr');
    return !!properties && children(properties).some(el => el.localName === kind);
  });
  for (const row of rows) {
    if (!row.parentNode) continue;
    let attached: Node | null = row;
    while (attached && attached.parentNode) attached = attached.parentNode;
    if (attached !== doc) continue;
    const properties = children(row).find(el => el.localName === 'trPr')!;
    const mark = children(properties).find(el => el.localName === kind)!;
    if (ctx.options.selected && !ctx.options.selected.has(mark)) continue;
    const revisions = revisionElementsIn(row);
    const anchors = inspectAnchors([row], false);
    let reason: string | null = anchors.ok ? null : anchors.reason;
    if (!reason && anchors.ok && anchors.comments.length && ctx.options.commentsOk && !ctx.options.commentsOk(anchors.comments)) {
      reason = 'a comment thread anchored here is also anchored outside the row that would be removed';
    }
    const table = (() => {
      let node = row.parentNode as Element | null;
      while (node && !(node.namespaceURI === W_NS && node.localName === 'tbl')) node = node.parentNode as Element | null;
      return node;
    })();
    if (!reason && !table) reason = 'the row is not inside a table';
    if (reason) { refuse(ctx, revisions, reason); continue; }
    if (anchors.ok) {
      for (const name of anchors.bookmarks) ctx.bookmarks.add(name);
      for (const id of anchors.comments) ctx.comments.add(id);
    }
    const siblings = throughWrappers(table!, 'tr');
    const index = siblings.indexOf(row);
    const removed = rowPlaces(row).map(place => ({ col: place.col, span: place.span, restart: verticalMerge(place.tc)?.getAttributeNS(W_NS, 'val') === 'restart' }));
    const below = siblings[index + 1];
    removeWithWrappers(row);
    for (const el of revisions) ctx.noteResolved(el);
    if (!throughWrappers(table!, 'tr').length) {
      const parent = table!.parentNode as Element;
      const after = table!.nextSibling;
      for (const el of revisionElementsIn(table!)) ctx.noteResolved(el);
      removeWithWrappers(table!);
      repairAfterTableRemoval(parent, after);
    } else {
      repairVerticalMerge(removed, below);
      touched.add(table!);
    }
  }
  // A table with a pending grid change is tidied when that change is resolved.
  for (const table of touched) if (table.parentNode) dropLoneRestarts(table);
  for (const table of touched) if (table.parentNode && !revisionElementsIn(table).some(el => el.localName === 'tblGridChange')) tidyGrid(table);
}

/**
 * A cell that was inserted (reject) or deleted (accept) goes with everything in it, as one unit. When that empties a
 * grid column in every row, the column goes from the grid too; a row left without cells goes, and so does a table left
 * without rows. The grid is rebuilt from the cells that stay, so several pending column changes resolve one by one.
 */
function resolveWholeCells(doc: Document, ctx: BlockContext): void {
  const kind = ctx.mode === 'accept' ? 'cellDel' : 'cellIns';
  const marked = Array.from(doc.getElementsByTagNameNS(W_NS, 'tc')).filter(cell => {
    const properties = children(cell).find(el => el.localName === 'tcPr');
    return !!properties && children(properties).some(el => el.localName === kind);
  });
  const tables = new Map<Element, Element[]>();
  for (const cell of marked) {
    const mark = children(children(cell).find(el => el.localName === 'tcPr')!).find(el => el.localName === kind)!;
    if (ctx.options.selected && !ctx.options.selected.has(mark)) continue;
    let table = cell.parentNode as Element | null;
    while (table && !(table.namespaceURI === W_NS && table.localName === 'tbl')) table = table.parentNode as Element | null;
    if (!table) continue;
    tables.set(table, [...(tables.get(table) ?? []), cell]);
  }
  for (const [table, cells] of tables) {
    const rows = throughWrappers(table, 'tr');
    const removedCells = new Set<Element>();
    const places = new Map<Element, { row: number; col: number; span: number }>();
    rows.forEach((row, r) => rowPlaces(row).forEach(place => places.set(place.tc, { row: r, col: place.col, span: place.span })));
    for (const cell of cells) {
      const revisions = revisionElementsIn(cell);
      const anchors = inspectAnchors([cell], false);
      let reason: string | null = anchors.ok ? null : anchors.reason;
      if (!reason && anchors.ok && anchors.comments.length && ctx.options.commentsOk && !ctx.options.commentsOk(anchors.comments)) {
        reason = 'a comment thread anchored here is also anchored outside the cell that would be removed';
      }
      if (!reason && !places.has(cell)) reason = 'the cell is not inside a row of its table';
      if (reason) { refuse(ctx, revisions, reason); continue; }
      if (anchors.ok) {
        for (const name of anchors.bookmarks) ctx.bookmarks.add(name);
        for (const id of anchors.comments) ctx.comments.add(id);
      }
      removedCells.add(cell);
    }
    if (!removedCells.size) continue;
    const columns = (() => {
      const grid = children(table).find(el => el.localName === 'tblGrid');
      return grid ? children(grid).filter(el => el.localName === 'gridCol').length : 0;
    })();
    // A grid column goes when every cell that covered it was removed and at least one was.
    const goes: number[] = [];
    for (let g = 0; g < columns; g++) {
      let removedHere = false;
      let keptHere = false;
      for (const [cell, place] of places) {
        if (g < place.col || g >= place.col + place.span) continue;
        if (removedCells.has(cell)) removedHere = true;
        else keptHere = true;
      }
      if (removedHere && !keptHere) goes.push(g);
    }
    for (const cell of removedCells) {
      for (const el of revisionElementsIn(cell)) ctx.noteResolved(el);
      removeWithWrappers(cell);
    }
    const grid = children(table).find(el => el.localName === 'tblGrid');
    if (grid) {
      const cols = children(grid).filter(el => el.localName === 'gridCol');
      for (const g of [...goes].reverse()) if (cols[g]) grid.removeChild(cols[g]);
    }
    // A row with no cell left, and a table with no row left, go too.
    for (const row of rows) {
      if (row.parentNode && !throughWrappers(row, 'tc').length) {
        for (const el of revisionElementsIn(row)) ctx.noteResolved(el);
        removeWithWrappers(row);
      }
    }
    if (!throughWrappers(table, 'tr').length) {
      const parent = table.parentNode as Element;
      const after = table.nextSibling;
      for (const el of revisionElementsIn(table)) ctx.noteResolved(el);
      removeWithWrappers(table);
      repairAfterTableRemoval(parent, after);
    } else if (!revisionElementsIn(table).some(el => el.localName === 'tblGridChange')) {
      tidyGrid(table);
    }
  }
}

/** A paragraph whose mark and whole content are one deletion (accept) or one insertion (reject) is removed as a unit. */
function resolveWholeParagraphs(doc: Document, ctx: BlockContext): void {
  const kind = ctx.mode === 'accept' ? 'del' : 'ins';
  for (const mark of revisionElementsIn(doc.documentElement).filter(el => el.localName === kind && isParagraphMark(el))) {
    const paragraph = mark.parentNode!.parentNode!.parentNode as Element;
    if (local(paragraph) !== 'p' || !paragraph.parentNode) continue;
    // A paragraph one author inserted and another deleted goes whichever way it is resolved: both marks sit on its paragraph mark.
    const markers = children(mark.parentNode as Element).map(el => el.localName);
    const bothMarks = markers.includes('ins') && markers.includes('del');
    if (!onlyWrapped(paragraph, bothMarks ? ['ins', 'del'] : [kind])) continue;
    const revisions = revisionElementsIn(paragraph);
    if (!allSelected(ctx, revisions)) continue;
    const reason = revisions.some(el => !['ins', 'del'].includes(el.localName) || (!bothMarks && el.localName !== kind && el !== mark && !isInside(el, kind)))
      ? 'the paragraph holds other revisions' : checkRemoval(ctx, [paragraph]);
    if (reason) { refuse(ctx, revisions, reason); continue; }
    commitRemoval(ctx, [paragraph]);
    for (const el of revisions) ctx.noteResolved(el);
  }
}

/** True when `el` sits below a w:<kind> wrapper (an insertion inside a deletion). */
function isInside(el: Element, kind: string): boolean {
  for (let n: Node | null = el.parentNode; n; n = n.parentNode) if (local(n) === kind) return true;
  return false;
}

/** Resolve supported revisions in one part. Unhandled structural revisions remain reported. */
export function resolveRevisions(documents: readonly Document[], mode: 'accept' | 'reject', options: { removeDeletedCells?: boolean; part?: string; selected?: ReadonlySet<Element>; nodeIdOf?: (element: Element) => string | undefined; commentsOk?: (ids: number[]) => boolean } = {}): RevisionResolution {
  const result: RevisionResolution = { resolved: 0, resolvedIds: [], byKind: {}, unresolved: [] };
  const noteResolved = (el: Element): void => {
    result.resolved++;
    result.byKind[el.localName] = (result.byKind[el.localName] ?? 0) + 1;
    const value = el.getAttributeNS(W_NS, 'id');
    if (value && /^\d+$/.test(value)) result.resolvedIds.push(Number(value));
  };
  for (const doc of documents) {
    // The mark properties of a paragraph mark that a resolved mark leaves empty are dropped at the end.
    const markHolders = new Set<Element>();
    for (const found of Array.from(doc.getElementsByTagName('*'))) {
      if (found.namespaceURI === W_NS && REVISION_NAMES.has(found.localName) && isParagraphMark(found)) markHolders.add(found.parentNode as Element);
    }
    const pending = new Set<Element>();
    const containsPending = (parent: Element): boolean => {
      for (const item of pending) for (let node: Node | null = item.parentNode; node; node = node.parentNode) if (node === parent) return true;
      if (options.selected) for (const child of Array.from(parent.getElementsByTagName('*'))) {
        if (child.namespaceURI === W_NS && REVISION_NAMES.has(child.localName) && !options.selected.has(child)) return true;
      }
      return false;
    };
    // A marker pass can detach whole subtrees that still hold revision elements; those are already gone.
    const isAttached = (element: Element): boolean => {
      let node: Node | null = element;
      while (node.parentNode) node = node.parentNode;
      return node === doc;
    };
    const isUnselectedRevision = (element: Element): boolean =>
      !!options.selected && element.namespaceURI === W_NS && REVISION_NAMES.has(element.localName) && !options.selected.has(element);
    const matchingRangeStart = (end: Element): Element | null => {
      const wanted = end.localName.replace('RangeEnd', 'RangeStart');
      const id = end.getAttributeNS(W_NS, 'id');
      for (let node: Node | null = end.previousSibling; node; node = node.previousSibling) {
        if (node.nodeType === 1 && (node as Element).namespaceURI === W_NS && (node as Element).localName === wanted && (node as Element).getAttributeNS(W_NS, 'id') === id) return node as Element;
      }
      return null;
    };
    const everyBetween = (start: Node, end: Node, test: (node: Node) => boolean): boolean => {
      for (let node: Node | null = start.nextSibling; node && node !== end; node = node.nextSibling) if (!test(node)) return false;
      return true;
    };
    const moveGroups = findMoveGroups(doc);
    const emptiedByReject = new Set<Element>();
    // Block-level pass: whole paragraphs, whole moves and inserted blocks go as a unit or not at all.
    const refused = new Map<Element, string>();
    const blockContext: BlockContext = { mode, options, refused, noteResolved, bookmarks: new Set(), comments: new Set() };
    resolveInsertedSdt(doc, blockContext);
    resolveParagraphMoves(doc, moveGroups, blockContext);
    resolveWholeRows(doc, blockContext);
    resolveWholeCells(doc, blockContext);
    resolveWholeParagraphs(doc, blockContext);
    for (const name of blockContext.bookmarks) (result.removedBookmarks ??= []).push(name);
    for (const id of blockContext.comments) (result.removedComments ??= []).push(id);
    if (blockContext.bookmarks.size) {
      const stale = new Map<string, number>();
      for (const name of blockContext.bookmarks) {
        let count = 0;
        for (const link of Array.from(doc.getElementsByTagNameNS(W_NS, 'hyperlink'))) if (link.getAttributeNS(W_NS, 'anchor') === name) count++;
        for (const instr of Array.from(doc.getElementsByTagNameNS(W_NS, 'instrText'))) if (new RegExp(`\\b(?:PAGEREF|REF|HYPERLINK\\s+\\\\l)\\s+"?${name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`).test(instr.textContent ?? '')) count++;
        if (count) stale.set(name, count);
      }
      if (stale.size) result.staleLinks = [...stale].map(([bookmark, count]) => ({ bookmark, count }));
    }
    const elements = Array.from(doc.getElementsByTagName('*')).filter(el => el.namespaceURI === W_NS && REVISION_NAMES.has(el.localName));
    rowsPendingDeletion = new WeakSet(
      elements.filter(el => el.localName === 'del' && local(el.parentNode) === 'trPr').map(el => (el.parentNode as Element).parentNode as Element)
    );
    for (const el of elements.reverse()) {
      if (options.selected && !options.selected.has(el)) continue;
      if (!el.parentNode || !isAttached(el)) continue;
      const kind = el.localName;
      const parent = el.parentNode as Element;
      const parentKind = local(parent);
      const grandparentKind = local(parent.parentNode);
      let insideUnsupportedMove = false;
      for (let ancestor: Node | null = el.parentNode; ancestor; ancestor = ancestor.parentNode) {
        if (ancestor.nodeType !== 1) continue;
        const element = ancestor as Element;
        if (element.namespaceURI === W_NS && (element.localName === 'moveFrom' || element.localName === 'moveTo')) {
          const group = moveGroups.get(element);
          if (!group || !group.valid) insideUnsupportedMove = true;
        }
      }
      let supported = true;
      let reason = 'revision kind or context is not supported';
      if (refused.has(el)) {
        reason = refused.get(el)!;
        supported = false;
      } else if (insideUnsupportedMove) {
        reason = 'the containing move group is incomplete or contains nested revisions';
        supported = false;
      } else if ((kind === 'moveFrom' || kind === 'moveTo') && isParagraphMark(el)) {
        // Handled with its whole group by the block pass. Still attached means that pass left it alone.
        reason = moveGroups.get(el)?.valid ? 'the move is only partly selected' : 'move ranges are incomplete, ambiguous or contain nested revisions';
        supported = false;
      } else if (kind === 'moveFrom' || kind === 'moveTo') {
        const group = moveGroups.get(el);
        if (!group || !group.valid) {
          reason = 'move ranges are incomplete, ambiguous or contain nested revisions';
          supported = false;
        }
        else {
          if ((kind === 'moveTo') === (mode === 'accept')) {
            if (kind === 'moveFrom') restoreDeletedText(el);
            unwrap(el);
          } else if (containsPending(el)) supported = false;
          else parent.removeChild(el);
          if (supported && group.members.every(member => !member.parentNode)) {
            for (const marker of group.markers) marker.parentNode?.removeChild(marker);
          }
        }
      } else if (kind === 'ins' || kind === 'del') {
        if (parentKind === 'rPr' && grandparentKind === 'pPr') {
          const removeMarkOnly = (kind === 'ins') === (mode === 'accept');
          if (removeMarkOnly) {
            const paragraph = parent.parentNode?.parentNode as Element | undefined;
            parent.removeChild(el);
            if (kind === 'del' && mode === 'reject' && paragraph) dropEmptiedLastParagraph(paragraph, emptiedByReject);
          } else {
            supported = mergeParagraphMark(el) || (repairFieldFragments(doc) && mergeParagraphMark(el));
            if (!supported) reason = 'paragraph mark cannot be merged safely with the next block';
          }
        } else if (parentKind === 'trPr') {
          const keepRow = (kind === 'ins') === (mode === 'accept');
          if (keepRow) parent.removeChild(el);
          else {
            const row = parent.parentNode as Element;
            const table = row?.parentNode as Element;
            if (local(row) !== 'tr' || local(table) !== 'tbl') supported = false;
            else if (containsPending(row)) supported = false;
            else if (children(table).filter(child => child.localName === 'tr').length > 1) table.removeChild(row);
            else if (local(table.parentNode) === 'tc' && children(table.parentNode as Element).filter(child => ['p', 'tbl'].includes(child.localName)).length === 1) supported = false;
            else table.parentNode?.removeChild(table);
          }
        } else if (kind === 'ins' && mode === 'accept') {
          unwrap(el);
        } else if (kind === 'del' && mode === 'reject') {
          restoreDeletedText(el);
          unwrap(el);
        } else {
          if (containsPending(el)) supported = false;
          else {
            parent.removeChild(el);
            if (kind === 'ins' && mode === 'reject') {
              // A link, simple field or smart tag that held only the insertion goes with it, as Word does.
              let holder = parent;
              while (['hyperlink', 'fldSimple', 'smartTag'].includes(local(holder)) && holder.parentNode && !children(holder).length) {
                const above = holder.parentNode as Element;
                above.removeChild(holder);
                holder = above;
              }
              if (local(holder) === 'p') emptiedByReject.add(holder);
            }
          }
        }
      } else if ((kind === 'cellIns' || kind === 'cellMerge') && mode === 'accept' && parentKind === 'tcPr') {
        parent.removeChild(el);
      } else if (kind === 'cellMerge' && mode === 'reject' && parentKind === 'tcPr') {
        // Back to the vertical merge state the cell had: vMergeOrig is rest (starts a merge), cont (continues one) or absent.
        const original = el.getAttributeNS(W_NS, 'vMergeOrig');
        for (const old of children(parent).filter(child => child.localName === 'vMerge')) parent.removeChild(old);
        if (original === 'rest' || original === 'cont') {
          const merge = parent.ownerDocument!.createElementNS(W_NS, parent.prefix ? `${parent.prefix}:vMerge` : 'vMerge');
          if (original === 'rest') merge.setAttributeNS(W_NS, parent.prefix ? `${parent.prefix}:val` : 'val', 'restart');
          parent.appendChild(merge);
          sortChildrenBySchema(parent, TCPR_CHILD_ORDER);
        }
        parent.removeChild(el);
      } else if (kind === 'cellDel' && mode === 'reject' && parentKind === 'tcPr') {
        parent.removeChild(el);
      } else if (kind === 'cellDel' && mode === 'accept' && parentKind === 'tcPr' && options.removeDeletedCells) {
        const cell = parent.parentNode as Element;
        if (local(cell) === 'tc' && cell.parentNode && !containsPending(cell)) cell.parentNode.removeChild(cell);
        else supported = false;
      } else if (kind === 'numberingChange' && mode === 'accept') {
        parent.removeChild(el);
      } else if (kind === 'tblGridChange' && parentKind === 'tblGrid') {
        if (mode === 'reject') {
          const old = children(el)[0];
          if (!old || old.localName !== 'tblGrid') supported = false;
          else {
            const table = parent.parentNode as Element;
            const before = gridEdges(parent);
            for (const child of children(parent)) if (child.localName === 'gridCol') parent.removeChild(child);
            for (const child of children(old)) parent.insertBefore(child.cloneNode(true), el);
            if (local(table) === 'tbl') { respan(table, before, gridEdges(parent)); tidyGrid(table); }
          }
        }
        if (supported) parent.removeChild(el);
      } else if (kind === `${parentKind}Change` && PROPERTY_KEEP[parentKind]) {
        if (mode === 'accept') parent.removeChild(el);
        else {
          const old = children(el)[0];
          if (!old || old.localName !== parentKind || old.namespaceURI !== W_NS) {
            supported = false;
            reason = 'previous revision properties are missing or have the wrong type';
          } else {
            for (const child of children(parent)) if (!PROPERTY_KEEP[parentKind].includes(child.localName)) parent.removeChild(child);
            const ref = ['pPr', 'trPr', 'tcPr'].includes(parentKind) ? parent.firstChild : el;
            for (const child of children(old)) parent.insertBefore(child.cloneNode(true), ref);
            parent.removeChild(el);
          }
        }
      } else if (/^customXml(Ins|MoveTo)Range(Start|End)$/.test(kind) && mode === 'accept') {
        // The markers only delimit content that stays. Drop them and keep the content.
        parent.removeChild(el);
      } else if (kind === 'customXmlInsRangeEnd' && mode === 'reject') {
        const start = matchingRangeStart(el);
        if (!start) {
          reason = 'the matching start marker is missing or in another container';
          supported = false;
        } else {
          const between: Node[] = [];
          for (let node: Node | null = start.nextSibling; node && node !== el; node = node.nextSibling) between.push(node);
          if (between.some(node => node.nodeType === 1 && (pending.has(node as Element) || containsPending(node as Element) || isUnselectedRevision(node as Element)))) {
            reason = 'the inserted content holds revisions that cannot be resolved';
            supported = false;
          } else {
            for (const node of between) parent.removeChild(node);
            parent.removeChild(start);
            parent.removeChild(el);
          }
        }
      } else if (kind === 'customXmlInsRangeStart' && mode === 'reject') {
        // Resolved together with its end marker, which is visited first.
        reason = 'the matching end marker is missing or in another container';
        supported = false;
      } else if (/^customXml(Del|MoveFrom)RangeEnd$/.test(kind)) {
        const start = matchingRangeStart(el);
        const empty = start && everyBetween(start, el, node => node.nodeType !== 1 && !(node.textContent ?? '').trim());
        if (start && empty) {
          for (let node: Node | null = start.nextSibling; node && node !== el;) { const next: Node | null = node.nextSibling; parent.removeChild(node); node = next; }
          parent.removeChild(start);
          parent.removeChild(el);
        } else {
          reason = 'customXml markers around deleted or moved content are not supported';
          supported = false;
        }
      } else if (/^customXml(Del|MoveFrom)RangeStart$/.test(kind)) {
        reason = 'customXml markers around deleted or moved content are not supported';
        supported = false;
      } else {
        supported = false;
      }
      if (!supported) {
        pending.add(el);
        const nodeId = options.nodeIdOf?.(el);
        const revisionId = el.getAttributeNS(W_NS, 'id');
        result.unresolved.push({ kind, count: 1, reason, part: options.part ?? 'word/document.xml', ...(nodeId ? {nodeId} : {}), ...(revisionId ? { revisionId } : {}) });
        continue;
      }
      noteResolved(el);
    }
    for (const holder of markHolders) {
      if (holder.parentNode && !children(holder).length && !Array.from(holder.attributes).length) holder.parentNode.removeChild(holder);
    }
  }
  return result;
}
