/**
 * Tracked cell merges and splits. Word records a horizontal merge, a split or an unmerge as a replaced row: the old row stays,
 * marked deleted, and the new row follows, marked inserted. `trackRowReplacements` runs an edit of a table and does that for
 * every row the edit changed or added, and records the old grid when the edit changed it.
 */
import { XMLSerializer } from '@xmldom/xmldom';
import { trackPropertyChanges } from './property-tracker';
import { trackDeletedRow, trackInsertedRow, type RevisionContext } from './tracked-marks';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const kids = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);
const local = (el: Element): string => el.localName ?? el.tagName.replace(/^.*:/, '');
/** The rows of a table, also those inside a content control. */
function rowsOf(parent: Element): Element[] {
  const out: Element[] = [];
  for (const el of kids(parent)) {
    if (local(el) === 'tr') out.push(el);
    else if (local(el) === 'sdt') for (const content of kids(el).filter((c) => local(c) === 'sdtContent')) out.push(...rowsOf(content));
  }
  return out;
}

/** Paragraph ids belong to one paragraph: a copy of a row must not repeat them. */
function stripIdentity(root: Element): void {
  for (const el of [root, ...Array.from(root.getElementsByTagName('*'))]) {
    for (const attr of Array.from(el.attributes)) {
      if (/(^|:)(paraId|textId)$/.test(attr.name) || attr.name === 'data-astra-id') el.removeAttribute(attr.name);
    }
  }
}

/** A row that is this author's own pending insertion: an edit of it needs no replacement, rejecting it removes the row. */
function ownPendingInsertion(row: Element, ctx: RevisionContext): boolean {
  const trPr = kids(row).find((c) => local(c) === 'trPr');
  const mark = trPr && kids(trPr).find((c) => local(c) === 'ins');
  return !!mark && (mark.getAttributeNS(W, 'author') || mark.getAttribute('w:author')) === ctx.author;
}

/** A copy of a row must not repeat the ids of the revisions inside the row it was copied from. */
const REVISION_TAGS = new Set(['ins', 'del', 'moveFrom', 'moveTo', 'moveFromRangeStart', 'moveToRangeStart', 'rPrChange', 'pPrChange', 'tcPrChange', 'trPrChange', 'tblPrChange', 'cellIns', 'cellDel', 'cellMerge', 'numberingChange']);
function renumber(root: Element, ctx: RevisionContext): void {
  for (const el of Array.from(root.getElementsByTagNameNS(W, '*'))) {
    if (REVISION_TAGS.has(local(el)) && (el.hasAttributeNS(W, 'id') || el.hasAttribute('w:id'))) el.setAttributeNS(W, 'w:id', String(ctx.next()));
  }
}

let tagCounter = 0;
/** One fresh 8-digit hex value per replacement: it links the old and new rows of one change (`w:rsidTr`). */
function newLink(): string {
  tagCounter = (tagCounter + 1) % 0xffff;
  return ((Date.now() & 0xffffff) * 256 + (tagCounter & 0xff)).toString(16).toUpperCase().padStart(8, '0').slice(-8);
}

function link(row: Element, value: string): void {
  row.setAttributeNS(W, 'w:rsidTr', value);
}

/** `rows` holds every row that belongs to a replacement: the new rows and the old ones kept as deleted. */
export async function trackRowReplacements<T>(
  tbl: Element,
  ctx: RevisionContext,
  mutate: () => Promise<T> | T,
  /** Rows that are replaced as a whole; other changed rows keep their own property changes. Default: every changed row. */
  replaced?: ReadonlySet<Element>
): Promise<{ result: T; ids: number[]; rows: Set<Element> }> {
  const before = new Map<Element, { copy: Element; xml: string }>();
  const serializer = new XMLSerializer();
  const text = (el: Element): string => serializer.serializeToString(el);
  for (const row of rowsOf(tbl)) before.set(row, { copy: row.cloneNode(true) as Element, xml: text(row) });

  const tracked = await trackPropertyChanges([tbl], ctx, mutate);
  const ids = [...tracked.ids];
  const newRows = new Set<Element>();
  const tag = newLink();
  const dropped = new Set<number>();
  // Where each surviving row starts: at its deleted copy when it is replaced.
  const start = new Map<Element, Element>();
  for (const row of rowsOf(tbl)) {
    const old = before.get(row);
    if (!old) {
      // A row the edit added (a split into rows).
      ids.push(...trackInsertedRow(row, ctx));
      newRows.add(row);
      start.set(row, row);
      continue;
    }
    if ((replaced && !replaced.has(row)) || ownPendingInsertion(row, ctx)) {
      start.set(row, row);
      continue;
    }
    // Property changes the tracker wrote inside a row that is replaced belong to the replaced row.
    for (const el of Array.from(row.getElementsByTagNameNS(W, '*')).filter((e) => ['tcPrChange', 'trPrChange'].includes(local(e)))) {
      dropped.add(Number(el.getAttributeNS(W, 'id') ?? el.getAttribute('w:id')));
      el.parentNode?.removeChild(el);
    }
    if (text(row) === old.xml) {
      start.set(row, row);
      continue;
    }
    const deleted = old.copy;
    stripIdentity(deleted);
    renumber(deleted, ctx);
    row.parentNode!.insertBefore(deleted, row);
    start.set(row, deleted);
    newRows.add(deleted);
    ids.push(...trackDeletedRow(deleted, ctx));
    ids.push(...trackInsertedRow(row, ctx));
    newRows.add(row);
  }
  // A row the edit removed (its content went into a merged cell) stays, deleted, where it was.
  const original = [...before.keys()];
  const present = new Set(rowsOf(tbl));
  original.forEach((row, i) => {
    if (present.has(row)) return;
    const next = original.slice(i + 1).find((r) => present.has(r));
    const gone = before.get(row)!.copy;
    stripIdentity(gone);
    renumber(gone, ctx);
    const anchor = next ? start.get(next)! : null;
    const lastRow = rowsOf(tbl).pop();
    if (anchor) anchor.parentNode!.insertBefore(gone, anchor);
    else if (lastRow) lastRow.parentNode!.insertBefore(gone, lastRow.nextSibling);
    else tbl.appendChild(gone);
    ids.push(...trackDeletedRow(gone, ctx));
    newRows.add(gone);
  });
  for (const row of newRows) link(row, tag);
  return { result: tracked.result, ids: ids.filter((id) => !dropped.has(id)), rows: newRows };
}
