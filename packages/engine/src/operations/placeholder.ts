/**
 * The `placeholder` key of `style` and `insert`: words that a person replaces later. They take the Placeholder character style, which `fill` and
 * the placeholder lists read, and, with a name, the bookmark `astra_slot_<name>` that keeps the name, as the built-in templates do.
 */
import type { DocxParser } from '../parser';
import { toError } from '../errors';
import { ensurePlaceholderStyle } from '../ooxml/placeholder-text';

export const SLOT_BOOKMARK_PREFIX = 'astra_slot_';
/** Word keeps 40 characters of a bookmark name, and the prefix takes 11 of them. */
const NAME_MAX = 29;

export interface PlaceholderMark {
  name?: string;
}

/** The mark that an operation asks for, at the top level or in `params`; undefined when it asks for none. */
export function placeholderOf(op: unknown): PlaceholderMark | undefined {
  const fields = op as { placeholder?: unknown; params?: { placeholder?: unknown } };
  const given = fields.placeholder ?? fields.params?.placeholder;
  if (given === undefined) return undefined;
  if (given === true) return {};
  const name = typeof given === 'object' && given !== null ? (given as { name?: unknown }).name : undefined;
  if (typeof given !== 'object' || given === null || Object.keys(given).some((key) => key !== 'name') || (name !== undefined && typeof name !== 'string')) {
    throw toError('E_VALIDATION', 'placeholder is true, or {"name":"client"}', 'pass placeholder: true, or placeholder: {"name": "client"} to give it the name that fill takes.');
  }
  if (name === undefined) return {};
  if (!/^[A-Za-z0-9_]+$/.test(name) || name.length > NAME_MAX || name.includes('__')) {
    throw toError('E_VALIDATION', `'${name.slice(0, 40)}' is not a placeholder name`, `use letters, digits and _, at most ${NAME_MAX} characters, without "__" (for example client_name).`);
  }
  return { name };
}

/** Makes the document ready for a mark: the Placeholder style is there, and the name is not in use, in the body or in another part. */
export function preparePlaceholder(parser: DocxParser, mark: PlaceholderMark): void {
  ensurePlaceholderStyle(parser.getStylesDom());
  if (mark.name === undefined) return;
  // Word compares bookmark names without regard to capitals.
  const wanted = `${SLOT_BOOKMARK_PREFIX}${mark.name}`.toLowerCase();
  const inBody = Array.from(parser.getDocumentDom()?.getElementsByTagName('w:bookmarkStart') ?? []).some((b) => (b.getAttribute('w:name') ?? '').toLowerCase() === wanted);
  const zip = parser.getZipAdapter();
  const elsewhere = (zip.entryNames?.() ?? [])
    .filter((entry) => /^word\/(header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(entry))
    .some((entry) => (zip.readTextOrNull(entry) ?? '').toLowerCase().includes(`w:name="${wanted}"`));
  if (inBody || elsewhere) {
    throw toError('E_VALIDATION', `the placeholder name "${mark.name}" is already in this document`, 'use another name, or omit name: fill also takes the words of a placeholder, with all:true for several places.');
  }
}

/** The refusal for a name that would have to stand for more than one place. */
export function oneNamedPlace(name: string): Error {
  return toError('E_VALIDATION', `the name "${name}" marks one place, and this operation reaches several`, 'target one paragraph and one match, or omit name: fill takes the words of a placeholder, with all:true for every place.');
}
