/**
 * Tracked property changes. An edit that changes the formatting of text, a paragraph, a table, a row, a cell or a
 * section is recorded the way Word records it: the new properties stay where they are and the old ones are kept in a
 * change element inside the container (`w:rPrChange`, `w:pPrChange`, `w:tblPrChange`, `w:trPrChange`, `w:tcPrChange`,
 * `w:sectPrChange`, and `w:tblGridChange` for the grid). Reject puts the old properties back; Accept drops the record.
 *
 * `trackPropertyChanges` takes a snapshot of the properties inside the scope, runs the edit, and records the
 * difference. It does not know what the edit does, so one function serves every property operation. A container that
 * already carries a change keeps it: the earliest original stays.
 */
import { createWordElement, stampRevision } from './ns';
import { sortChildrenBySchema, PPR_CHILD_ORDER, RPR_CHILD_ORDER, TBLPR_CHILD_ORDER, TCPR_CHILD_ORDER, TRPR_CHILD_ORDER } from './schema-order';
import type { RevisionContext } from './tracked-marks';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

interface Kind {
  /** The element that holds the properties, under its owner. */
  container: string;
  change: string;
  /** Children that are not properties of this container. */
  skip: ReadonlySet<string>;
  order?: readonly string[];
}

const KINDS: Record<string, Kind> = {
  // owner element name -> how its properties are kept
  p: { container: 'pPr', change: 'pPrChange', skip: new Set(['rPr', 'sectPr', 'pPrChange']), order: PPR_CHILD_ORDER },
  r: { container: 'rPr', change: 'rPrChange', skip: new Set(['ins', 'del', 'moveFrom', 'moveTo', 'rPrChange']), order: RPR_CHILD_ORDER },
  tbl: { container: 'tblPr', change: 'tblPrChange', skip: new Set(['tblPrChange']), order: TBLPR_CHILD_ORDER },
  tr: { container: 'trPr', change: 'trPrChange', skip: new Set(['ins', 'del', 'trPrChange']), order: TRPR_CHILD_ORDER },
  tc: { container: 'tcPr', change: 'tcPrChange', skip: new Set(['cellIns', 'cellDel', 'cellMerge', 'tcPrChange']), order: TCPR_CHILD_ORDER },
};
const SECT: Kind = { container: 'sectPr', change: 'sectPrChange', skip: new Set(['headerReference', 'footerReference', 'sectPrChange']) };

const local = (el: Element): string => el.localName ?? el.tagName.replace(/^.*:/, '');
const kids = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);
const isW = (el: Element): boolean => el.namespaceURI === W;

/** A string that is the same for properties that mean the same (order and prefixes do not count). */
function canon(el: Element): string {
  const attrs = Array.from(el.attributes ?? []).filter(a => !a.name.startsWith('xmlns')).map(a => `${(a.localName ?? a.name).replace(/^.*:/, '')}=${a.value}`).sort().join(',');
  const inner = kids(el).map(canon).sort().join('');
  return `<${local(el)} ${attrs}>${inner}</>`;
}
const canonProps = (container: Element | undefined, kind: Kind): string =>
  container ? kids(container).filter(c => !(isW(c) && kind.skip.has(local(c)))).map(canon).sort().join('') : '';
const cloneProps = (container: Element | undefined, kind: Kind): Element[] =>
  container ? kids(container).filter(c => !(isW(c) && kind.skip.has(local(c)))).map(c => c.cloneNode(true) as Element) : [];
const containerOf = (owner: Element, kind: Kind): Element | undefined => kids(owner).find(c => isW(c) && local(c) === kind.container);
const changeOf = (container: Element | undefined, kind: Kind): Element | undefined => container ? kids(container).find(c => isW(c) && local(c) === kind.change) : undefined;

/** `prior` is the change the container already carried before the edit: the earliest original stays even if the edit rebuilds the container. */
interface Snap { kind: Kind; canon: string; props: Element[]; prior?: Element }

/** Length of a run in the paragraph text, for finding the old formatting of a run that was split. */
function runLength(run: Element): number {
  let n = 0;
  for (const c of kids(run)) {
    const name = local(c);
    if (name === 't') n += (c.textContent ?? '').length;
    else if (['tab', 'br', 'cr', 'noBreakHyphen', 'softHyphen', 'sym', 'footnoteReference', 'endnoteReference', 'commentReference', 'drawing', 'pict', 'object'].includes(name)) n += 1;
  }
  return n;
}
const insideDeleted = (el: Element): boolean => {
  for (let n = el.parentNode; n; n = n.parentNode) if (n.nodeType === 1 && isW(n as Element) && local(n as Element) === 'del') return true;
  return false;
};

interface RunSpan { run: Element; start: number; end: number; snap: Snap }

function ownersIn(root: Element): { owners: Element[]; sections: Element[] } {
  const owners: Element[] = [];
  const sections: Element[] = [];
  const walk = (el: Element): void => {
    if (isW(el)) {
      const name = local(el);
      if (KINDS[name] && !(name === 'r' && insideDeleted(el))) owners.push(el);
      if (name === 'sectPr') sections.push(el);
    }
    for (const c of kids(el)) {
      // Do not descend into property containers: a nested sectPr inside pPr is reached from its paragraph.
      if (isW(c) && ['rPr', 'tblPr', 'trPr', 'tcPr'].includes(local(c))) continue;
      walk(c);
    }
  };
  walk(root);
  return { owners, sections };
}

function snapshot(roots: Element[]): { byOwner: Map<Element, Snap>; sections: Map<Element, Snap>; grids: Map<Element, Element[]>; runs: Map<Element, RunSpan[]> } {
  const byOwner = new Map<Element, Snap>();
  const sections = new Map<Element, Snap>();
  const grids = new Map<Element, Element[]>();
  const runs = new Map<Element, RunSpan[]>();
  for (const root of roots) {
    // A scope may be a paragraph, a table, or a section properties element itself.
    const found = ownersIn(root);
    if (isW(root) && local(root) === 'sectPr') found.sections.push(root);
    for (const owner of found.owners) {
      const kind = KINDS[local(owner)];
      const container = containerOf(owner, kind);
      byOwner.set(owner, { kind, canon: canonProps(container, kind), props: cloneProps(container, kind), prior: changeOf(container, kind)?.cloneNode(true) as Element | undefined });
      if (local(owner) === 'tbl') {
        const grid = kids(owner).find(c => isW(c) && local(c) === 'tblGrid');
        if (grid) grids.set(owner, kids(grid).filter(c => local(c) === 'gridCol').map(c => c.cloneNode(true) as Element));
      }
    }
    for (const section of found.sections) {
      if (!sections.has(section)) sections.set(section, { kind: SECT, canon: canonProps(section, SECT), props: cloneProps(section, SECT), prior: changeOf(section, SECT)?.cloneNode(true) as Element | undefined });
    }
    for (const p of found.owners.filter(o => local(o) === 'p')) {
      let at = 0;
      const spans: RunSpan[] = [];
      for (const r of Array.from(p.getElementsByTagNameNS(W, 'r'))) {
        if (insideDeleted(r)) continue;
        const length = runLength(r);
        spans.push({ run: r, start: at, end: at + length, snap: byOwner.get(r)! });
        at += length;
      }
      runs.set(p, spans);
    }
  }
  return { byOwner, sections, grids, runs };
}

function addChange(container: Element, kind: Kind, old: Element[], ctx: RevisionContext, ids: number[]): void {
  if (kids(container).some(c => isW(c) && local(c) === kind.change)) return;
  const doc = container.ownerDocument!;
  const change = createWordElement(doc, `w:${kind.change}`);
  const id = ctx.next();
  ids.push(id);
  stampRevision(change, id, ctx.author, ctx.date);
  const holder = createWordElement(doc, `w:${kind.container}`);
  for (const c of old) holder.appendChild(c.cloneNode(true));
  if (kind === SECT) spellOutOrientation(holder, container);
  change.appendChild(holder);
  container.appendChild(change);
}

/**
 * Word's Reject of a section change restores only the attributes the old properties write: a page size with no
 * `w:orient` (portrait, the default) left the section marked landscape with portrait width. When the new page size
 * has an orientation, the old one states its own.
 */
function spellOutOrientation(old: Element, now: Element): void {
  const pageSize = (sectPr: Element) => kids(sectPr).find(c => isW(c) && local(c) === 'pgSz');
  const was = pageSize(old);
  const is = pageSize(now);
  // An attribute set by an edit may carry no namespace; one read from the file has it.
  const orientOf = (el: Element) => el.getAttributeNS(W, 'orient') || el.getAttribute('w:orient');
  if (was && is && orientOf(is) && !orientOf(was)) was.setAttributeNS(W, 'w:orient', 'portrait');
}

function ensureContainer(owner: Element, kind: Kind): Element {
  let container = containerOf(owner, kind);
  if (!container) {
    container = createWordElement(owner.ownerDocument!, `w:${kind.container}`);
    // A row's properties follow its table-level exceptions; every other container is the first child of its owner.
    const exceptions = kind.container === 'trPr' ? kids(owner).find(c => local(c) === 'tblPrEx') : undefined;
    owner.insertBefore(container, exceptions ? exceptions.nextSibling : owner.firstChild);
  }
  return container;
}

/**
 * Run `mutate` and record every property change it made inside `scope`. Returns what `mutate` returns, with the
 * revision ids it recorded.
 */
export async function trackPropertyChanges<T>(scope: Element[], ctx: RevisionContext, mutate: () => Promise<T> | T): Promise<{ result: T; ids: number[] }> {
  const before = snapshot(scope);
  const result = await mutate();
  const ids: number[] = [];

  // Owners may have been created or removed by the edit; look at what is there now.
  const roots = scope.filter(root => root.parentNode || local(root) === 'sectPr');
  const after = snapshot(roots);
  const stored = before;

  for (const [owner, now] of after.byOwner) {
    const name = local(owner);
    let old = stored.byOwner.get(owner);
    if (!old && name === 'r') {
      // A run made by splitting one: take the formatting of the old run that held its first character.
      const paragraph = (() => { for (let n = owner.parentNode; n; n = n.parentNode) if (n.nodeType === 1 && local(n as Element) === 'p') return n as Element; return undefined; })();
      const spans = paragraph ? after.runs.get(paragraph) : undefined;
      const oldSpans = paragraph ? stored.runs.get(paragraph) : undefined;
      const mine = spans?.find(s => s.run === owner);
      if (mine && oldSpans) {
        const hit = oldSpans.find(s => s.snap && s.start <= mine.start && (mine.start < s.end || (s.start === s.end && s.start === mine.start)))
          ?? oldSpans.find(s => s.snap && s.start === mine.start);
        old = hit?.snap;
      }
      if (!old) old = { kind: KINDS.r, canon: '', props: [] };
    }
    if (!old) {
      // A new paragraph, table, row or cell that the edit made is not a change of properties.
      continue;
    }
    const current = containerOf(owner, now.kind);
    if (old.prior) {
      // The earliest original stays, also when the edit rebuilt the container and lost the record.
      if (!changeOf(current, now.kind)) {
        const container = ensureContainer(owner, now.kind);
        container.appendChild(old.prior.cloneNode(true));
        if (now.kind.order) sortChildrenBySchema(container, now.kind.order);
      }
      continue;
    }
    if (old.canon === now.canon) continue;
    const container = ensureContainer(owner, now.kind);
    addChange(container, now.kind, old.props, ctx, ids);
    if (now.kind.order) sortChildrenBySchema(container, now.kind.order);
  }
  for (const [section, now] of after.sections) {
    const old = stored.sections.get(section);
    if (!old) continue;
    if (old.prior) {
      if (!changeOf(section, SECT)) section.appendChild(old.prior.cloneNode(true));
      continue;
    }
    if (old.canon === now.canon) continue;
    addChange(section, SECT, old.props, ctx, ids);
  }
  for (const [table, oldCols] of stored.grids) {
    const grid = kids(table).find(c => isW(c) && local(c) === 'tblGrid');
    if (!grid || !table.parentNode) continue;
    const now = kids(grid).filter(c => local(c) === 'gridCol').map(c => c.getAttributeNS(W, 'w')).join(',');
    const was = oldCols.map(c => c.getAttributeNS(W, 'w')).join(',');
    if (now === was || kids(grid).some(c => local(c) === 'tblGridChange')) continue;
    const doc = grid.ownerDocument!;
    const change = createWordElement(doc, 'w:tblGridChange');
    const id = ctx.next();
    ids.push(id);
    // The schema gives a grid change an id only: no author and no date.
    change.setAttributeNS(W, 'w:id', String(id));
    const holder = createWordElement(doc, 'w:tblGrid');
    for (const c of oldCols) holder.appendChild(c);
    change.appendChild(holder);
    grid.appendChild(change);
  }
  return { result, ids };
}
