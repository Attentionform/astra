/**
 * The Contents page of a template. A template has a table of contents of its own headings. Once the body is composed the contents are built
 * again from the headings that are there, in the same transaction, so a file opened anywhere shows a table of contents of its text, with the
 * page numbers estimated (Word asks to update the fields and corrects them; ASTra's renders correct them too). A body with no heading gets a
 * field that says how to build it, and a later compose that brings headings builds it.
 */
import type { DocumentAST, Node } from '../ast';
import type { Operation } from '../operation-schema';
import { CONTENTS_PLACEHOLDER } from '../templates/lib';

const text = (el: Element | undefined): string => (el?.textContent ?? '').trim();

/** How many fields a paragraph opens, less how many it closes. */
const fieldDepth = (el: Element): number =>
  Array.from(el.getElementsByTagName('w:fldChar')).reduce((depth, mark) => {
    const type = mark.getAttribute('w:fldCharType');
    return depth + (type === 'begin' ? 1 : type === 'end' ? -1 : 0);
  }, 0);

export interface TemplateContents {
  headingId?: string;
  /** The paragraphs of the table of contents field. */
  fieldIds: string[];
  title: string;
  levels: number;
  /** The field holds the sentence that says how to build it, not entries. */
  waiting: boolean;
}

/** The table of contents of the document and the heading above it, or null when there is none. */
export function findTemplateContents(ast: DocumentAST): TemplateContents | null {
  for (const section of ast.sections) {
    for (let i = 0; i < section.nodes.length; i++) {
      const node: Node = section.nodes[i];
      const xml = node.xml as Element | undefined;
      if (!xml || xml.tagName !== 'w:p') continue;
      const instr = Array.from(xml.getElementsByTagName('w:instrText')).map((e) => e.textContent ?? '').join('');
      if (!/^\s*TOC\b/.test(instr)) continue;
      const fieldIds = [node.id];
      let depth = fieldDepth(xml);
      for (let j = i + 1; depth > 0 && j < section.nodes.length; j++) {
        fieldIds.push(section.nodes[j].id);
        depth += fieldDepth(section.nodes[j].xml as Element);
      }
      const levelMatch = /\\o\s+"1-(\d)"/.exec(instr);
      const before = i > 0 ? section.nodes[i - 1] : undefined;
      const beforeXml = before?.xml as Element | undefined;
      const isHeading = beforeXml?.getElementsByTagName('w:pStyle')[0]?.getAttribute('w:val') === 'TOCHeading';
      return {
        ...(isHeading && before ? { headingId: before.id } : {}),
        fieldIds,
        title: isHeading ? text(beforeXml) || 'Contents' : 'Contents',
        levels: levelMatch ? Number(levelMatch[1]) : 3,
        waiting: text(xml).includes(CONTENTS_PLACEHOLDER),
      };
    }
  }
  return null;
}

/** The operations that build the table of contents again in place: the new one before the old heading, then the old heading and field removed. */
export function rebuildContentsOperations(found: TemplateContents, waiting = false): Operation[] {
  return [
    { action: 'field', operation: 'insertTOC', anchor: found.headingId ?? found.fieldIds[0], position: 'before', title: found.title, levels: found.levels, ...(waiting ? { placeholderText: CONTENTS_PLACEHOLDER } : {}) } as Operation,
    { action: 'delete', target: [...(found.headingId ? [found.headingId] : []), ...found.fieldIds] } as Operation,
  ];
}
