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

/** The contents entries that still read the old words of a rewritten heading: the node of each, and what to replace in it. */
export function staleContentsEntries(ast: DocumentAST, before: ReadonlyMap<string, string>): Array<{ target: string; find: string; text: string }> {
  const changed = new Map<string, { from: string; to: string }>();
  for (const [name, to] of contentsHeadings(ast)) {
    const from = before.get(name);
    if (from && from !== to) changed.set(name, { from, to });
  }
  if (changed.size === 0) return [];
  const stale: Array<{ target: string; find: string; text: string }> = [];
  for (const node of nodesOf(ast)) {
    for (const link of paragraphsOf(node).flatMap((paragraph) => Array.from(paragraph.getElementsByTagName('w:hyperlink')) as Element[])) {
      const entry = changed.get(link.getAttribute('w:anchor') ?? '');
      // Words that stand twice in the node cannot be told apart: that entry waits for Update Field.
      if (entry && visibleText(link).includes(entry.from) && visibleText(node.xml as Element).split(entry.from).length === 2) stale.push({ target: node.id, find: entry.from, text: entry.to });
    }
  }
  return stale;
}
