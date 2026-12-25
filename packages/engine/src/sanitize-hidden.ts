/**
 * Hidden text: what Word does not show and anyone can switch on. Sanitize removes it or keeps it as told.
 *
 * A run is hidden by its own `w:vanish`, or else by its styles (paragraph and character style toggle each other, ECMA-376 17.7.3), and
 * a table row by `w:trPr/w:hidden`. Field characters and instructions are left alone, so a field stays whole and the hidden entries of an
 * index stay; what such a field shows goes with the rest of the hidden text. What only removed text led to goes with it: its footnote,
 * the address of its link, the picture or chart of its drawing.
 */
import { DOMParser } from './ooxml/dom-parser';
import { XMLSerializer } from '@xmldom/xmldom';
import { createWordElement } from './ooxml/ns';
import { appendInSchemaOrder, RPR_CHILD_ORDER } from './ooxml/schema-order';
import { dropRelationships } from './sanitize-leftovers';

type Parts = Map<string, Buffer>;

/** The parts that hold text a reader sees: the body, headers, footers, notes, comments and the glossary. */
const TEXT_PART = /^word\/(?!(?:styles|stylesWithEffects|numbering|settings|fontTable|webSettings)\.xml$)(?!theme\/|charts\/|diagrams\/|embeddings\/|media\/)[^]*\.xml$/i;
/** What a run can hold that a reader does not take for text: field structure and the marks that point back at a note. */
const NOT_CONTENT = new Set(['w:rPr', 'm:rPr', 'w:fldChar', 'w:instrText', 'w:delInstrText', 'w:footnoteRef', 'w:endnoteRef', 'w:commentReference', 'w:annotationRef', 'w:separator', 'w:continuationSeparator', 'w:lastRenderedPageBreak']);
/** Elements that only hold runs, and go when the last one does. */
const RUN_HOLDERS = new Set(['w:hyperlink', 'w:fldSimple', 'w:ins', 'w:del', 'w:moveFrom', 'w:moveTo', 'w:smartTag', 'w:dir', 'w:bdo', 'w:customXml', 'm:oMath', 'm:oMathPara']);
/** What a holder of runs can keep when the last run has gone. */
const HOLDER_PROPERTIES = new Set(['w:fldData', 'w:customXmlPr', 'w:smartTagPr', 'm:oMathParaPr']);
/** Containers that must hold a paragraph. */
const NEEDS_PARAGRAPH = new Set(['w:tc', 'w:hdr', 'w:ftr', 'w:footnote', 'w:endnote', 'w:comment', 'w:txbxContent', 'w:docPartBody']);

const elements = (parent: Element | Document | undefined, tag: string): Element[] => Array.from(parent?.getElementsByTagName(tag) ?? []) as Element[];
const children = (parent: Element | undefined): Element[] => Array.from(parent?.childNodes ?? []).filter((node) => node.nodeType === 1) as Element[];
const child = (parent: Element | undefined, tag: string): Element | undefined => children(parent).find((element) => element.tagName === tag);
/** `true`, `false`, or nothing when the property is not set here. */
const onOff = (properties: Element | undefined, tag: string): boolean | undefined => {
  const element = child(properties, tag);
  return element ? !/^(?:0|false|off|none)$/i.test(element.getAttribute('w:val') ?? '') : undefined;
};
const styleOf = (properties: Element | undefined, tag: string): string | undefined => child(properties, tag)?.getAttribute('w:val') || undefined;

/** The nearest ancestor with a tag. A text box starts anew: what is around its anchor does not reach into it. */
const above = (node: Element, tag: string): Element | undefined => {
  for (let at = node.parentNode as Element | null; at && at.nodeType === 1 && at.tagName !== 'w:txbxContent'; at = at.parentNode as Element | null) {
    if (at.tagName === tag) return at;
  }
  return undefined;
};

/** Elements that hold rows, cells or runs in place of their parent: content controls, custom XML and tracked changes. */
const WRAPPERS = new Set(['w:sdt', 'w:sdtContent', 'w:customXml', 'w:ins', 'w:del', 'w:moveFrom', 'w:moveTo']);

/** The rows of a table or the cells of a row, those inside a content control too, and none of a table within. */
const within = (container: Element, tag: string): Element[] => children(container).flatMap((e) => (e.tagName === tag ? [e] : WRAPPERS.has(e.tagName) ? within(e, tag) : []));

/** The conditions of a table style that apply to a cell, the one that wins last. */
function cellConditions(table: Element, rows: ReadonlyMap<Element, number>, row: Element, cell: Element): string[] {
  const look = child(child(table, 'w:tblPr'), 'w:tblLook');
  const bits = Number.parseInt(look?.getAttribute('w:val') ?? '04A0', 16);
  const on = (name: string, bit: number): boolean => {
    const own = look?.getAttribute(`w:${name}`);
    return own ? /^(?:1|true|on)$/i.test(own) : (bits & bit) !== 0;
  };
  const cells = within(row, 'w:tc');
  const [r, c] = [rows.get(row) ?? -1, cells.indexOf(cell)];
  const first = on('firstRow', 0x20) && r === 0;
  const last = on('lastRow', 0x40) && r === rows.size - 1;
  const left = on('firstColumn', 0x80) && c === 0;
  const right = on('lastColumn', 0x100) && c === cells.length - 1;
  const band = (at: number, skipFirst: boolean): number => (at - (skipFirst ? 1 : 0)) % 2;
  return [
    'wholeTable',
    ...(!on('noVBand', 0x400) && !left && !right ? [band(c, on('firstColumn', 0x80)) === 0 ? 'band1Vert' : 'band2Vert'] : []),
    ...(!on('noHBand', 0x200) && !first && !last ? [band(r, on('firstRow', 0x20)) === 0 ? 'band1Horz' : 'band2Horz'] : []),
    ...(left ? ['firstCol'] : []),
    ...(right ? ['lastCol'] : []),
    ...(first ? ['firstRow'] : []),
    ...(last ? ['lastRow'] : []),
    ...(first && left ? ['nwCell'] : []),
    ...(first && right ? ['neCell'] : []),
    ...(last && left ? ['swCell'] : []),
    ...(last && right ? ['seCell'] : []),
  ];
}

/** Whether a run is hidden, from the styles of the package, as Word decides it. */
function hiddenness(styles: Document | undefined): (run: Element) => boolean {
  const byId = new Map(elements(styles, 'w:style').map((style) => [style.getAttribute('w:styleId') ?? '', style]));
  const defaultParagraph = elements(styles, 'w:style').find((style) => style.getAttribute('w:type') === 'paragraph' && /^(?:1|true|on)$/i.test(style.getAttribute('w:default') ?? ''));
  const chain = (id: string | undefined): Element[] => {
    const found: Element[] = [];
    for (let style = id === undefined ? undefined : byId.get(id); style && found.length < 20; style = byId.get(styleOf(style, 'w:basedOn') ?? '')) found.push(style);
    return found;
  };
  /** The closest setting in the chain of styles it is based on. */
  const fromStyle = (id: string | undefined): boolean | undefined => chain(id).map((style) => onOff(child(style, 'w:rPr'), 'w:vanish')).find((value) => value !== undefined);
  // The place of each row, read once a table: a lookup made for every run would grow with the square of the rows.
  const places = new Map<Element, Map<Element, number>>();
  const placesOf = (table: Element): Map<Element, number> => {
    let found = places.get(table);
    if (!found) places.set(table, (found = new Map(within(table, 'w:tr').map((row, at) => [row, at]))));
    return found;
  };
  const fromTable = (paragraph: Element | undefined): boolean | undefined => {
    const cell = paragraph && above(paragraph, 'w:tc');
    const row = cell && above(cell, 'w:tr');
    const table = row && above(row, 'w:tbl');
    if (!table) return undefined;
    const id = styleOf(child(table, 'w:tblPr'), 'w:tblStyle');
    for (const condition of cellConditions(table, placesOf(table), row, cell).reverse()) {
      for (const style of chain(id)) {
        const part = children(style).find((e) => e.tagName === 'w:tblStylePr' && e.getAttribute('w:type') === condition);
        const value = onOff(child(part, 'w:rPr'), 'w:vanish');
        if (value !== undefined) return value;
      }
    }
    return fromStyle(id);
  };
  const byDefault = onOff(elements(elements(styles, 'w:rPrDefault')[0], 'w:rPr')[0], 'w:vanish') ?? false;
  return (run) => {
    const properties = child(run, 'w:rPr');
    const direct = onOff(properties, 'w:vanish');
    if (direct !== undefined) return direct;
    const paragraph = above(run, 'w:p');
    const levels = [
      fromStyle(styleOf(child(paragraph, 'w:pPr'), 'w:pStyle') ?? defaultParagraph?.getAttribute('w:styleId') ?? undefined),
      fromStyle(styleOf(properties, 'w:rStyle')),
      fromTable(paragraph),
    ].filter((level) => level !== undefined);
    // Hidden by default stays hidden unless a style says it is not; otherwise each style that hides turns it over.
    if (byDefault) return !levels.includes(false);
    return levels.filter(Boolean).length % 2 === 1;
  };
}

interface HiddenContent {
  runs: Element[];
  rows: Element[];
}

const hiddenContent = (doc: Document, isHidden: (run: Element) => boolean): HiddenContent => {
  const rows = elements(doc, 'w:tr').filter((row) => onOff(child(row, 'w:trPr'), 'w:hidden') === true);
  const gone = new Set(rows);
  const inHiddenRow = (node: Element): boolean => {
    for (let at = node.parentNode as Element | null; at && at.nodeType === 1; at = at.parentNode as Element | null) {
      if (gone.has(at)) return true;
    }
    return false;
  };
  const runs = [...elements(doc, 'w:r'), ...elements(doc, 'm:r')].filter((run) => !inHiddenRow(run) && children(run).some((part) => !NOT_CONTENT.has(part.tagName)) && isHidden(run));
  return { runs, rows };
};

const parse = (data: Buffer | undefined): Document | undefined => (data === undefined ? undefined : new DOMParser().parseFromString(data.toString('utf8'), 'text/xml'));

function* textParts(files: ReadonlyMap<string, Buffer>): Generator<[string, Document, HiddenContent]> {
  const isHidden = hiddenness(parse(files.get('word/styles.xml')));
  for (const [name, data] of files) {
    // Only a part that could hide something is read as XML.
    if (!TEXT_PART.test(name) || !/<[wm]:r[\s>/]/.test(data.toString('utf8'))) continue;
    const doc = parse(data)!;
    yield [name, doc, hiddenContent(doc, isHidden)];
  }
}

/** How many pieces of hidden text, and hidden table rows, a package holds. */
export function countHidden(files: ReadonlyMap<string, Buffer>): number {
  let count = 0;
  for (const [, , found] of textParts(files)) count += found.runs.length + found.rows.length;
  return count;
}

const remove = (element: Element): void => void element.parentNode?.removeChild(element);

/** A paragraph left with nothing but its properties, whose end mark is hidden too, takes its line with it. */
function removeEmptiedParagraph(paragraph: Element): void {
  const properties = child(paragraph, 'w:pPr');
  if (onOff(child(properties, 'w:rPr'), 'w:vanish') !== true || child(properties, 'w:sectPr')) return;
  if (children(paragraph).some((part) => part.tagName === 'w:r' || RUN_HOLDERS.has(part.tagName) || /^m:|^w:sdt$/.test(part.tagName))) return;
  // A cell, a note and a header each need a paragraph.
  if (!children(paragraph.parentNode as Element).some((other) => other !== paragraph && other.tagName === 'w:p')) return;
  // The ends of bookmarks and comment ranges stay where the paragraph stood, so that no range loses one or turns around.
  for (const mark of children(paragraph).filter((part) => /^w:(?:bookmark|commentRange|perm)(?:Start|End)$/.test(part.tagName))) {
    paragraph.parentNode!.insertBefore(mark, paragraph);
  }
  remove(paragraph);
}

const spanOf = (cell: Element): number => Number(child(child(cell, 'w:tcPr'), 'w:gridSpan')?.getAttribute('w:val') ?? 1);

const gridColumns = (row: Element): Array<[number, Element]> => {
  let at = Number(child(child(row, 'w:trPr'), 'w:gridBefore')?.getAttribute('w:val') ?? 0);
  return within(row, 'w:tc').map((cell) => {
    const start = at;
    at += spanOf(cell);
    return [start, cell];
  });
};

const merge = (cell: Element): Element | undefined => child(child(cell, 'w:tcPr'), 'w:vMerge');

/** A cell merged downwards that starts in a row that goes starts in the next row instead. */
function passOnMergedCells(row: Element, rows: readonly Element[]): void {
  const below = rows[rows.indexOf(row) + 1];
  if (!below) return;
  const next = gridColumns(below);
  for (const [column, cell] of gridColumns(row)) {
    if (merge(cell)?.getAttribute('w:val') !== 'restart') continue;
    for (const [at, follower] of next) {
      const continued = at >= column && at < column + spanOf(cell) ? merge(follower) : undefined;
      if (continued && continued.getAttribute('w:val') !== 'restart') continued.setAttribute('w:val', 'restart');
    }
  }
}

/** Removes the relationships that only removed content of a part used, and what nothing else points to. */
function dropUnused(files: Parts, touched: Set<string>, part: string, gone: readonly Element[]): void {
  const ids = new Set<string>();
  for (const element of gone.flatMap((root) => [root, ...elements(root, '*')])) {
    for (const item of Array.from(element.attributes)) if (item.name.startsWith('r:')) ids.add(item.value);
  }
  const xml = files.get(part)!.toString('utf8');
  for (const id of [...ids]) if (new RegExp(`\\br:\\w+=["']${id.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}["']`).test(xml)) ids.delete(id);
  if (ids.size > 0) dropRelationships(files, touched, part, ids);
}

/** Removes the hidden text of a package and what only it led to. Returns how many pieces went. */
export function removeHidden(files: Parts, touched: Set<string>): number {
  const styles = parse(files.get('word/styles.xml'));
  let removed = 0;
  const notes = { footnote: new Set<string>(), endnote: new Set<string>() };
  const write = (name: string, doc: Document) => {
    files.set(name, Buffer.from(new XMLSerializer().serializeToString(doc), 'utf8'));
    touched.add(name);
  };
  for (const [name, doc, found] of [...textParts(files)]) {
    const paragraphs = new Set<Element>(elements(doc, 'w:p').filter((p) => onOff(child(child(p, 'w:pPr'), 'w:rPr'), 'w:vanish') === true));
    if (found.runs.length === 0 && found.rows.length === 0 && paragraphs.size === 0) continue;
    const gone: Element[] = [];
    const holders = new Set<Element>();
    const links = new Set(found.runs.map((run) => above(run, 'w:hyperlink')).filter((link) => link !== undefined));
    // Runs a reader sees in a table: a table style can hide them once a row above them has gone.
    const before = hiddenness(styles);
    const shown = found.rows.length === 0 ? [] : elements(doc, 'w:r').filter((run) => above(run, 'w:tbl') && !before(run));
    for (const run of found.runs) {
      for (const part of children(run)) {
        if (NOT_CONTENT.has(part.tagName)) continue;
        gone.push(part);
        remove(part);
      }
      if (children(run).every((part) => part.tagName === 'w:rPr' || part.tagName === 'm:rPr')) {
        holders.add(run.parentNode as Element);
        remove(run);
      }
    }
    for (const holder of holders) {
      for (let at = holder; RUN_HOLDERS.has(at.tagName) && !children(at).some((part) => !HOLDER_PROPERTIES.has(part.tagName)); ) {
        const up = at.parentNode as Element;
        gone.push(at);
        remove(at);
        at = up;
      }
    }
    // A link that shows nothing any more goes too; the field characters it held stay where they were.
    for (const link of links) {
      if (!link.parentNode || elements(link, 'w:r').some((run) => children(run).some((part) => !NOT_CONTENT.has(part.tagName)))) continue;
      for (const part of children(link)) link.parentNode!.insertBefore(part, link);
      gone.push(link);
      remove(link);
    }
    const rowsOf = new Map<Element, Element[]>();
    for (const row of found.rows) {
      const table = above(row, 'w:tbl');
      let rows = table && (rowsOf.get(table) ?? within(table, 'w:tr'));
      if (table && rows) {
        passOnMergedCells(row, rows);
        rows = rows.filter((other) => other !== row);
        rowsOf.set(table, rows);
      }
      // A content control that held only this row goes with it.
      let out = row;
      for (let at = out.parentNode as Element; at !== table && WRAPPERS.has(at.tagName) && within(at, 'w:tr').length === 1; at = at.parentNode as Element) out = at;
      gone.push(out);
      remove(out);
      if (!table || (rows?.length ?? 0) > 0) continue;
      let dead = table;
      for (let at = dead.parentNode as Element; WRAPPERS.has(at.tagName) && !children(at).some((other) => other !== dead && other.tagName !== 'w:sdtPr' && other.tagName !== 'w:sdtEndPr'); at = at.parentNode as Element) dead = at;
      const container = dead.parentNode as Element;
      remove(dead);
      if (NEEDS_PARAGRAPH.has(container.tagName) && within(container, 'w:p').length === 0) container.appendChild(createWordElement(doc, 'w:p'));
    }
    // The rows have moved up, so their places are read again.
    const after = hiddenness(styles);
    for (const run of shown) {
      if (!run.parentNode || !after(run)) continue;
      let properties = child(run, 'w:rPr');
      if (!properties) properties = run.insertBefore(createWordElement(doc, 'w:rPr'), run.firstChild);
      const off = createWordElement(doc, 'w:vanish');
      off.setAttribute('w:val', '0');
      appendInSchemaOrder(properties, off, RPR_CHILD_ORDER);
    }
    for (const paragraph of paragraphs) if (paragraph.parentNode) removeEmptiedParagraph(paragraph);
    const count = found.runs.length + found.rows.length;
    if (count === 0 && [...paragraphs].every((paragraph) => paragraph.parentNode)) continue;
    removed += count;
    write(name, doc);

    // What the removed content pointed at, and nothing else in the part still does.
    for (const element of gone.flatMap((root) => [root, ...elements(root, '*')])) {
      if (element.tagName === 'w:footnoteReference') notes.footnote.add(element.getAttribute('w:id') ?? '');
      if (element.tagName === 'w:endnoteReference') notes.endnote.add(element.getAttribute('w:id') ?? '');
    }
    dropUnused(files, touched, name, gone);
  }
  for (const kind of ['footnote', 'endnote'] as const) {
    const part = `word/${kind}s.xml`;
    // A note that shown text still points at stays.
    for (const [name, data] of files) {
      if (!TEXT_PART.test(name)) continue;
      for (const use of data.toString('utf8').matchAll(new RegExp(`<w:${kind}Reference\\b[^>]*\\bw:id=["'](-?\\d+)["']`, 'g'))) notes[kind].delete(use[1]!);
    }
    const doc = notes[kind].size > 0 ? parse(files.get(part)) : undefined;
    if (!doc) continue;
    const gone = elements(doc, `w:${kind}`).filter((note) => notes[kind].has(note.getAttribute('w:id') ?? '') && !note.getAttribute('w:type'));
    for (const note of gone) remove(note);
    write(part, doc);
    dropUnused(files, touched, part, gone);
  }
  return removed;
}
