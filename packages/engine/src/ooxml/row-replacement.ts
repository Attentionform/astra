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
const rowsOf = (tbl: Element): Element[] => kids(tbl).filter((el) => local(el) === 'tr');

/** Paragraph ids belong to one paragraph: a copy of a row must not repeat them. */
function stripIdentity(root: Element): void {
  for (const el of [root, ...Array.from(root.getElementsByTagName('*'))]) {
    for (const attr of Array.from(el.attributes)) {
      if (/(^|:)(paraId|textId)$/.test(attr.name) || attr.name === 'data-astra-id') el.removeAttribute(attr.name);
    }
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
    if (replaced && !replaced.has(row)) {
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
    const anchor = next ? start.get(next)! : null;
    const lastRow = rowsOf(tbl).pop();
    tbl.insertBefore(gone, anchor ?? (lastRow ? lastRow.nextSibling : null));
    ids.push(...trackDeletedRow(gone, ctx));
    newRows.add(gone);
  });
  for (const row of newRows) link(row, tag);
  return { result: tracked.result, ids: ids.filter((id) => !dropped.has(id)), rows: newRows };
}
