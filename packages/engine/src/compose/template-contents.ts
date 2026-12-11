/**
 * The Contents page of a template. A template has a Contents heading and a table of contents field that says "Right-click and choose Update
 * Field". Once the body is composed the contents are built from the headings, in the same transaction, so a file opened anywhere shows a table
 * of contents, with the page numbers estimated (Word asks to update the fields and corrects them; ASTra's renders correct them too).
 */
import type { DocumentAST, Node } from '../ast';
import type { Operation } from '../operation-schema';
import { CONTENTS_PLACEHOLDER } from '../templates/lib';

const text = (el: Element | undefined): string => (el?.textContent ?? '').trim();

/** The placeholder of the Contents page and the heading above it, or null when the document has no unfilled Contents page. */
export function findContentsPlaceholder(ast: DocumentAST): { headingId?: string; placeholderId: string; title: string; levels: number } | null {
  for (const section of ast.sections) {
    for (let i = 0; i < section.nodes.length; i++) {
      const node: Node = section.nodes[i];
      const xml = node.xml as Element | undefined;
      if (!xml || xml.tagName !== 'w:p' || !text(xml).includes(CONTENTS_PLACEHOLDER)) continue;
      const instr = Array.from(xml.getElementsByTagName('w:instrText')).map((e) => e.textContent ?? '').join('');
      if (!/^\s*TOC\b/.test(instr)) continue;
      const levelMatch = /\\o\s+"1-(\d)"/.exec(instr);
      const before = i > 0 ? section.nodes[i - 1] : undefined;
      const beforeXml = before?.xml as Element | undefined;
      const style = beforeXml?.getElementsByTagName('w:pStyle')[0]?.getAttribute('w:val');
      const isHeading = style === 'TOCHeading';
      return {
        ...(isHeading && before ? { headingId: before.id } : {}),
        placeholderId: node.id,
        title: isHeading ? text(beforeXml) || 'Contents' : 'Contents',
        levels: levelMatch ? Number(levelMatch[1]) : 3,
      };
    }
  }
  return null;
}

/** The operations that build the contents in place of the placeholder: a table of contents before the heading, then the old heading and placeholder removed. */
export function fillContentsOperations(found: NonNullable<ReturnType<typeof findContentsPlaceholder>>): Operation[] {
  const anchor = found.headingId ?? found.placeholderId;
  return [
    { action: 'field', operation: 'insertTOC', anchor, position: 'before', title: found.title, levels: found.levels } as Operation,
    { action: 'delete', target: found.headingId ? [found.headingId, found.placeholderId] : [found.placeholderId] } as Operation,
  ];
}
