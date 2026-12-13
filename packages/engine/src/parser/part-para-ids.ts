/**
 * Stable paragraph ids for the headers and footers.
 *
 * A body paragraph gets its id when the document opens: the `w14:paraId` it carries, or a minted one. A header or
 * footer part is read from the package when it is needed, so its paragraphs get ids the same way from one function:
 * the `w14:paraId` the paragraph carries when it is valid and not used anywhere else, otherwise an id made from the part
 * name and the paragraph's position, so a change of its text does not change its id. The same part gives the same ids on
 * every read. When the part is saved,
 * every paragraph that had no id of its own is written with the id the caller was given, so the id stays when the file
 * is opened again. A part that no edit changed is not rewritten.
 */
import { XMLSerializer } from '@xmldom/xmldom';
import { DOMParser } from '../ooxml/dom-parser';
import { generateValidParaId } from '../ooxml/schema-order';
import { isValidParaId, W14_NS, XMLNS_NS } from './para-ids';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** The package parts whose paragraphs get ids here. */
export const ID_PART = /^word\/(?:header|footer)\d*\.xml$/;

/** The parts with the paragraphs of footnotes and endnotes. Their ids are given out apart, and a repeated one stops no save. */
export const NOTE_PARTS = ['word/endnotes.xml', 'word/footnotes.xml'];

const natural = (a: string, b: string): number => a.localeCompare(b, 'en', { numeric: true });

/** The names of the header and footer parts, in the order ids are given out. */
export function idPartNames(entryNames: Iterable<string>): string[] {
  return Array.from(entryNames).filter((n) => ID_PART.test(n)).sort(natural);
}

const upper = (id: string): string => id.toUpperCase();

export interface PartParagraphIds {
  part: string;
  /** One id per `w:p`, in document order. */
  ids: string[];
  /** For each paragraph: true when the id is the `w14:paraId` it carries. */
  native: boolean[];
  /** Ids carried by this part that were already used by an earlier paragraph or by the body. */
  duplicates: { paraId: string; index: number }[];
}

/**
 * Gives every paragraph of the parts an id that is unique across `taken` (the ids of the body) and the parts.
 * `reserved` ids (those of notes and comments) are never minted. `taken` is not changed.
 */
export function assignPartParagraphIds(
  parts: { name: string; xml: string }[],
  taken: ReadonlySet<string>,
  reserved: ReadonlySet<string> = new Set()
): PartParagraphIds[] {
  const parsed = parts
    .slice()
    .sort((a, b) => natural(a.name, b.name))
    .map((p) => ({ name: p.name, paragraphs: Array.from(new DOMParser().parseFromString(p.xml, 'text/xml').getElementsByTagNameNS(W, 'p')) }));
  const used = new Set<string>(Array.from(taken, upper));
  const avoid = new Set<string>([...used, ...Array.from(reserved, upper)]);
  for (const part of parsed) for (const p of part.paragraphs) {
    const v = nativeId(p);
    if (v) avoid.add(upper(v));
  }
  const out: PartParagraphIds[] = [];
  for (const part of parsed) {
    const result: PartParagraphIds = { part: part.name, ids: [], native: [], duplicates: [] };
    part.paragraphs.forEach((p, index) => {
      const v = nativeId(p);
      if (v && !used.has(upper(v))) {
        used.add(upper(v));
        result.ids.push(upper(v));
        result.native.push(true);
        return;
      }
      if (v) result.duplicates.push({ paraId: upper(v), index });
      const seed = `hf_${part.name}_${index}`;
      let id: string;
      let attempt = 0;
      do {
        id = generateValidParaId(seed, attempt++);
      } while (avoid.has(id));
      used.add(id);
      avoid.add(id);
      result.ids.push(id);
      result.native.push(false);
    });
    out.push(result);
  }
  return out;
}

function nativeId(p: Element): string | null {
  const v = p.getAttributeNS(W14_NS, 'paraId') || p.getAttribute('w14:paraId');
  return v && isValidParaId(v) ? v : null;
}

/** Writes the ids into the part's XML: every paragraph whose attribute is not its id. Returns the XML unchanged when none is. */
export function stampPartParagraphIds(xml: string, ids: string[]): string {
  const dom = new DOMParser().parseFromString(xml, 'text/xml');
  const paragraphs = Array.from(dom.getElementsByTagNameNS(W, 'p'));
  if (paragraphs.length !== ids.length) return xml;
  // The namespace is declared on the root first: set on a paragraph it would be declared again on each one.
  const root = dom.documentElement;
  if (root && !root.hasAttribute('xmlns:w14')) root.setAttributeNS(XMLNS_NS, 'xmlns:w14', W14_NS);
  let changed = false;
  paragraphs.forEach((p, i) => {
    const current = nativeId(p);
    if (current && upper(current) === ids[i]) return;
    p.setAttributeNS(W14_NS, 'w14:paraId', ids[i]);
    changed = true;
  });
  if (!changed) return xml;
  return new XMLSerializer().serializeToString(dom);
}
