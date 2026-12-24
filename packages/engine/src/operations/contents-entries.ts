/**
 * The entries of a table of contents that name a heading which an operation has rewritten. The page numbers stay; only the words of the
 * heading are written over, as Update Field in Word would.
 */
import type { DocumentAST, Node } from '../ast';
import { visibleText } from '../ooxml/paragraph-text';

const nodesOf = (ast: DocumentAST): Node[] => ast.sections.flatMap((section) => [...(section.heading ? [section.heading] : []), ...section.nodes]);

const paragraphsOf = (node: Node): Element[] => {
  const xml = node.xml as Element | undefined;
  if (!xml?.getElementsByTagName) return [];
  return xml.tagName === 'w:p' ? [xml] : (Array.from(xml.getElementsByTagName('w:p')) as Element[]);
};

/** The words of each heading that a table of contents points at, by the name of its bookmark. */
export function contentsHeadings(ast: DocumentAST): Map<string, string> {
  const headings = new Map<string, string>();
  for (const paragraph of nodesOf(ast).flatMap(paragraphsOf)) {
    for (const mark of Array.from(paragraph.getElementsByTagName('w:bookmarkStart')) as Element[]) {
      const name = mark.getAttribute('w:name') ?? '';
      if (name.startsWith('_Toc')) headings.set(name, visibleText(paragraph).trim());
    }
  }
  return headings;
}

/** Writes the new words of a heading over the old ones in its contents entries. */
export function renameContentsEntries(ast: DocumentAST, before: ReadonlyMap<string, string>): void {
  const changed = new Map<string, { from: string; to: string }>();
  for (const [name, to] of contentsHeadings(ast)) {
    const from = before.get(name);
    if (from && from !== to) changed.set(name, { from, to });
  }
  if (changed.size === 0) return;
  for (const node of nodesOf(ast)) {
    let renamed = false;
    for (const paragraph of paragraphsOf(node)) {
      for (const link of Array.from(paragraph.getElementsByTagName('w:hyperlink')) as Element[]) {
        const entry = changed.get(link.getAttribute('w:anchor') ?? '');
        if (!entry) continue;
        const texts = Array.from(link.getElementsByTagName('w:t')) as Element[];
        // The words may stand in several runs; a number or a page number beside them stays.
        const at = texts.map((t) => t.textContent ?? '').join('').indexOf(entry.from);
        if (at < 0) continue;
        const end = at + entry.from.length;
        let start = 0;
        for (const text of texts) {
          const own = text.textContent ?? '';
          const from = start;
          start += own.length;
          if (start <= at || from >= end) continue;
          text.textContent = own.slice(0, Math.max(0, at - from)) + (from <= at ? entry.to : '') + own.slice(Math.max(0, end - from));
          text.setAttribute('xml:space', 'preserve');
        }
        renamed = true;
      }
    }
    if (!renamed) continue;
    node.version += 1;
    if (node.metadata) node.metadata.text = visibleText(node.xml as Element);
  }
}
