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
import { dropRelationships } from './sanitize-leftovers';

type Parts = Map<string, Buffer>;

/** The parts that hold text a reader sees: the body, headers, footers, notes, comments and the glossary. */
const TEXT_PART = /^word\/(?!(?:styles|stylesWithEffects|numbering|settings|fontTable|webSettings)\.xml$)(?!theme\/|charts\/|diagrams\/|embeddings\/|media\/)[^]*\.xml$/i;
/** What a run can hold that a reader does not take for text: field structure and the marks that point back at a note. */
const NOT_CONTENT = new Set(['w:rPr', 'w:fldChar', 'w:instrText', 'w:delInstrText', 'w:footnoteRef', 'w:endnoteRef', 'w:commentReference', 'w:annotationRef', 'w:separator', 'w:continuationSeparator', 'w:lastRenderedPageBreak']);
/** Elements that only hold runs, and go when the last one does. */
const RUN_HOLDERS = new Set(['w:hyperlink', 'w:fldSimple', 'w:ins', 'w:del', 'w:moveFrom', 'w:moveTo', 'w:smartTag']);

const elements = (parent: Element | Document | undefined, tag: string): Element[] => Array.from(parent?.getElementsByTagName(tag) ?? []) as Element[];
const children = (parent: Element | undefined): Element[] => Array.from(parent?.childNodes ?? []).filter((node) => node.nodeType === 1) as Element[];
const child = (parent: Element | undefined, tag: string): Element | undefined => children(parent).find((element) => element.tagName === tag);
/** `true`, `false`, or nothing when the property is not set here. */
const onOff = (properties: Element | undefined, tag: string): boolean | undefined => {
  const element = child(properties, tag);
  return element ? !/^(?:0|false|off|none)$/i.test(element.getAttribute('w:val') ?? '') : undefined;
};
const styleOf = (properties: Element | undefined, tag: string): string | undefined => child(properties, tag)?.getAttribute('w:val') || undefined;

/** Whether a run is hidden, from the styles of the package. */
function hiddenness(styles: Document | undefined): (run: Element) => boolean {
  const byId = new Map(elements(styles, 'w:style').map((style) => [style.getAttribute('w:styleId') ?? '', style]));
  const defaultParagraph = elements(styles, 'w:style').find((style) => style.getAttribute('w:type') === 'paragraph' && /^(?:1|true|on)$/i.test(style.getAttribute('w:default') ?? ''));
  const fromStyle = (id: string | undefined): boolean | undefined => {
    for (let depth = 0, style = id === undefined ? undefined : byId.get(id); style && depth < 20; depth++) {
      const own = onOff(child(style, 'w:rPr'), 'w:vanish');
      if (own !== undefined) return own;
      style = byId.get(styleOf(style, 'w:basedOn') ?? '');
    }
    return undefined;
  };
  const byDefault = onOff(elements(elements(styles, 'w:rPrDefault')[0], 'w:rPr')[0], 'w:vanish') ?? false;
  const above = (node: Element, tag: string): Element | undefined => {
    for (let at = node.parentNode as Element | null; at && at.nodeType === 1; at = at.parentNode as Element | null) {
      if (at.tagName === tag) return at;
    }
    return undefined;
  };
  return (run) => {
    const properties = child(run, 'w:rPr');
    const direct = onOff(properties, 'w:vanish');
    if (direct !== undefined) return direct;
    const paragraph = above(run, 'w:p');
    const table = paragraph && above(paragraph, 'w:tbl');
    const levels = [
      fromStyle(styleOf(child(paragraph, 'w:pPr'), 'w:pStyle') ?? defaultParagraph?.getAttribute('w:styleId') ?? undefined),
      fromStyle(styleOf(properties, 'w:rStyle')),
      fromStyle(styleOf(child(table, 'w:tblPr'), 'w:tblStyle')),
    ].filter((level) => level !== undefined);
    return levels.length === 0 ? byDefault : levels.filter(Boolean).length % 2 === 1;
  };
}

interface HiddenContent {
  runs: Element[];
  rows: Element[];
}

const hiddenContent = (doc: Document, isHidden: (run: Element) => boolean): HiddenContent => {
  const rows = elements(doc, 'w:tr').filter((row) => onOff(child(row, 'w:trPr'), 'w:hidden') === true);
  const inHiddenRow = (node: Element): boolean => {
    for (let at = node.parentNode as Element | null; at && at.nodeType === 1; at = at.parentNode as Element | null) {
      if (rows.includes(at)) return true;
    }
    return false;
  };
  const runs = elements(doc, 'w:r').filter((run) => !inHiddenRow(run) && children(run).some((part) => !NOT_CONTENT.has(part.tagName)) && isHidden(run));
  return { runs, rows };
};

const parse = (data: Buffer | undefined): Document | undefined => (data === undefined ? undefined : new DOMParser().parseFromString(data.toString('utf8'), 'text/xml'));

function* textParts(files: ReadonlyMap<string, Buffer>): Generator<[string, Document, HiddenContent]> {
  const isHidden = hiddenness(parse(files.get('word/styles.xml')));
  for (const [name, data] of files) {
    // Only a part that could hide something is read as XML.
    if (!TEXT_PART.test(name) || !/<w:r[\s>/]/.test(data.toString('utf8'))) continue;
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
  remove(paragraph);
}

/** Removes the hidden text of a package and what only it led to. Returns how many pieces went. */
export function removeHidden(files: Parts, touched: Set<string>): number {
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
    for (const run of found.runs) {
      for (const part of children(run)) {
        if (NOT_CONTENT.has(part.tagName)) continue;
        gone.push(part);
        remove(part);
      }
      if (children(run).every((part) => part.tagName === 'w:rPr')) {
        holders.add(run.parentNode as Element);
        remove(run);
      }
    }
    for (const holder of holders) {
      for (let at = holder; RUN_HOLDERS.has(at.tagName) && !children(at).some((part) => part.tagName !== 'w:fldData'); ) {
        const up = at.parentNode as Element;
        gone.push(at);
        remove(at);
        at = up;
      }
    }
    for (const row of found.rows) {
      const table = row.parentNode as Element;
      gone.push(row);
      remove(row);
      if (elements(table, 'w:tr').length === 0) {
        const cell = table.parentNode as Element;
        remove(table);
        if (cell.tagName === 'w:tc' && !child(cell, 'w:p')) cell.appendChild(doc.createElement('w:p'));
      }
    }
    for (const paragraph of paragraphs) if (paragraph.parentNode) removeEmptiedParagraph(paragraph);
    const count = found.runs.length + found.rows.length;
    if (count === 0 && [...paragraphs].every((paragraph) => paragraph.parentNode)) continue;
    removed += count;
    write(name, doc);

    // What the removed content pointed at, and nothing else in the part still does.
    const ids = new Set<string>();
    for (const element of gone.flatMap((root) => [root, ...elements(root, '*')])) {
      if (element.tagName === 'w:footnoteReference') notes.footnote.add(element.getAttribute('w:id') ?? '');
      if (element.tagName === 'w:endnoteReference') notes.endnote.add(element.getAttribute('w:id') ?? '');
      for (const item of Array.from(element.attributes)) if (item.name.startsWith('r:')) ids.add(item.value);
    }
    const xml = files.get(name)!.toString('utf8');
    for (const id of [...ids]) if (new RegExp(`\\br:[\\w]+="${id}"`).test(xml)) ids.delete(id);
    if (ids.size > 0) dropRelationships(files, touched, name, ids);
  }
  for (const kind of ['footnote', 'endnote'] as const) {
    const part = `word/${kind}s.xml`;
    const doc = notes[kind].size > 0 ? parse(files.get(part)) : undefined;
    if (!doc) continue;
    for (const note of elements(doc, `w:${kind}`)) if (notes[kind].has(note.getAttribute('w:id') ?? '') && !note.getAttribute('w:type')) remove(note);
    write(part, doc);
  }
  return removed;
}
