/**
 * The fonts a document names belong in its font table, as Word lists them; a name that is missing there is reported by the export check and
 * gives readers nothing to choose a substitute by. A batch that starts to use a font adds its entry. Names that were already missing before
 * the batch are left as the file had them.
 */
import { elementsNamed } from '../ooxml/elements-named';
import { XMLSerializer } from '@xmldom/xmldom';
import type { DocxParser } from '../parser';
import { createWordElement } from '../ooxml/ns';
import { DOMParser } from '../ooxml/dom-parser';
import { assertNoXxe } from '../ooxml/xxe-guard';

const PART = 'word/fontTable.xml';
const SLOTS = ['w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'];

function readTable(parser: DocxParser): Document | undefined {
  const zip = parser.getZipAdapter();
  if (!zip.hasFile(PART)) return undefined;
  const xml = zip.readText(PART);
  assertNoXxe(xml, PART);
  return new DOMParser().parseFromString(xml, 'text/xml') as unknown as Document;
}

/** Fonts that the body and the styles name and the font table does not list. */
export function unlistedFonts(parser: DocxParser): string[] {
  const table = readTable(parser);
  if (!table) return [];
  const listed = new Set(Array.from(table.getElementsByTagName('w:font')).map((font) => (font.getAttribute('w:name') ?? '').toLowerCase()));
  const used = new Map<string, string>();
  for (const dom of [parser.getDocumentDom(), parser.getStylesDom()]) {
    for (const fonts of dom ? elementsNamed(dom, 'w:rFonts') : []) {
      for (const slot of SLOTS) {
        const name = fonts.getAttribute(slot);
        if (name && !listed.has(name.toLowerCase())) used.set(name.toLowerCase(), name);
      }
    }
  }
  return [...used.values()];
}

/** Lists the fonts that have been named since `before` was read. */
export function listNewFonts(parser: DocxParser, before: readonly string[]): void {
  const known = new Set(before.map((name) => name.toLowerCase()));
  const added = unlistedFonts(parser).filter((name) => !known.has(name.toLowerCase()));
  const table = added.length ? readTable(parser) : undefined;
  if (!table) return;
  for (const name of added) {
    const font = createWordElement(table, 'w:font');
    font.setAttribute('w:name', name);
    for (const [tag, value] of [['w:charset', '00'], ['w:family', 'auto'], ['w:pitch', 'variable']]) {
      const child = createWordElement(table, tag);
      child.setAttribute('w:val', value);
      font.appendChild(child);
    }
    table.documentElement.appendChild(font);
  }
  parser.getZipAdapter().writeText(PART, new XMLSerializer().serializeToString(table as never));
}
