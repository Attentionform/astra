/**
 * Footnote and endnote ids in the order of their marks. Word finds a note by its id; LibreOffice and other readers take the notes in the
 * order the note part lists them, so a note inserted before an earlier one would show the other note's text. After a batch that changes
 * the order of the marks, the ids are given out again in that order and the note part lists its notes the same way. A note whose mark the
 * batch removed is removed from the part. The separator notes
 * (ids -1 and 0, or any note with a `w:type`) are not notes of the text and stay as they are.
 */
import { elementsNamed } from '../ooxml/elements-named';
import { XMLSerializer } from '@xmldom/xmldom';
import { DOMParser } from '../ooxml/dom-parser';
import type { DocxParser } from '../parser';
import { assertNoXxe } from '../ooxml/xxe-guard';

const KINDS = [
  { part: 'word/footnotes.xml', note: 'w:footnote', mark: 'w:footnoteReference' },
  { part: 'word/endnotes.xml', note: 'w:endnote', mark: 'w:endnoteReference' },
] as const;

export type NoteMarkOrder = string[][];

const marksOf = (parser: DocxParser, mark: string): Element[] => elementsNamed(parser.getDocumentDom(), mark) as unknown as Element[];

const insideMoveFrom = (el: Element): boolean => {
  for (let node = el.parentNode as Element | null; node; node = node.parentNode as Element | null) {
    if (node.tagName === 'w:moveFrom') return true;
  }
  return false;
};

/** The note ids in the order their marks stand in the body. A tracked move counts where the text moved to. */
function idsInOrder(parser: DocxParser, mark: string): string[] {
  const marks = marksOf(parser, mark);
  const kept = new Set(marks.filter((el) => !insideMoveFrom(el)).map((el) => el.getAttribute('w:id') ?? ''));
  const ids = marks.filter((el) => !insideMoveFrom(el) || !kept.has(el.getAttribute('w:id') ?? '')).map((el) => el.getAttribute('w:id') ?? '');
  return [...new Set(ids)];
}

/** The order of the note marks, to compare against after a batch. */
export function noteMarkOrder(parser: DocxParser): NoteMarkOrder {
  return KINDS.map((kind) => idsInOrder(parser, kind.mark));
}

/** Renumbers and reorders the notes of each kind whose marks are no longer in the order they had in `before`. */
export function orderNotesAfter(parser: DocxParser, before: NoteMarkOrder): void {
  const zip = parser.getZipAdapter();
  KINDS.forEach((kind, index) => {
    const order = idsInOrder(parser, kind.mark);
    if (order.join() === before[index].join() || !zip.hasFile(kind.part)) return;
    // A note whose last mark this batch removed goes too: its text would stay in the file, unseen but readable.
    const gone = new Set(before[index].filter((id) => !order.includes(id)));

    const xml = zip.readText(kind.part);
    assertNoXxe(xml, kind.part);
    const dom = new DOMParser().parseFromString(xml, 'text/xml');
    const all = (Array.from(dom.getElementsByTagName(kind.note)) as unknown as Element[]).filter((note) => !note.getAttribute('w:type'));
    const dropped = all.filter((note) => gone.has(note.getAttribute('w:id') ?? ''));
    for (const note of dropped) note.parentNode?.removeChild(note as never);
    const notes = all.filter((note) => !dropped.includes(note));
    const byId = new Map(notes.map((note) => [note.getAttribute('w:id') ?? '', note]));
    const marked = order.filter((id) => byId.has(id));
    // Nothing to write when the ids already rise with the marks and the part lists them so.
    const listed = notes.map((note) => note.getAttribute('w:id') ?? '').filter((id) => order.includes(id));
    if (dropped.length === 0 && listed.join() === marked.join() && marked.every((id, i) => i === 0 || Number(marked[i - 1]) < Number(id))) return;

    // The same ids as before, handed out in reading order, so a note that has no mark keeps its own.
    const ids = [...marked].sort((a, b) => Number(a) - Number(b));
    const renamed = new Map(marked.map((id, i) => [id, ids[i]]));
    for (const el of marksOf(parser, kind.mark)) {
      const next = renamed.get(el.getAttribute('w:id') ?? '');
      if (next !== undefined) el.setAttribute('w:id', next);
    }
    for (const [id, next] of renamed) byId.get(id)!.setAttribute('w:id', next);

    const root = dom.documentElement;
    for (const id of marked) root.appendChild(byId.get(id)! as never);
    zip.writeText(kind.part, new XMLSerializer().serializeToString(dom));
  });
}
