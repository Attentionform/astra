import { DOMParser } from './dom-parser';

/**
 * The paragraph styles of a table of contents: `TOCHeading` for its title and `TOC1` to `TOC9` for its entries. A document
 * that already has one of them keeps its own definition; only missing styles are added. The indent of an entry matches the
 * indent the entries are written with, so a Word update leaves the layout as it was.
 */
export const TOC_ENTRY_INDENT_TWIPS = 280;

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function heading(): string {
  return `<w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="9"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>`;
}

function entry(level: number): string {
  const indent = level > 1 ? `<w:ind w:left="${(level - 1) * TOC_ENTRY_INDENT_TWIPS}"/>` : '';
  return `<w:style w:type="paragraph" w:styleId="TOC${level}"><w:name w:val="toc ${level}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:autoRedefine/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="100"/>${indent}</w:pPr></w:style>`;
}

/** Adds the missing styles for entries up to `levels`. Returns the elements it added, or an empty list when the document has no styles part. */
export function ensureTocStyles(stylesDom: Document | null, levels: number): Element[] {
  if (!stylesDom) return [];
  const root = stylesDom.getElementsByTagName('w:styles')[0];
  if (!root) return [];
  const have = new Set(Array.from(stylesDom.getElementsByTagName('w:style')).map((s) => s.getAttribute('w:styleId')));
  const wanted: Array<[string, string]> = [['TOCHeading', heading()]];
  for (let level = 1; level <= Math.min(9, Math.max(1, levels)); level++) wanted.push([`TOC${level}`, entry(level)]);
  const added: Element[] = [];
  for (const [id, xml] of wanted) {
    if (have.has(id)) continue;
    const fragment = new DOMParser().parseFromString(xml.replace('<w:style ', `<w:style xmlns:w="${W_NS}" `), 'text/xml').documentElement;
    if (!fragment) continue;
    const node = stylesDom.importNode(fragment, true) as Element;
    root.appendChild(node);
    added.push(node);
  }
  return added;
}
