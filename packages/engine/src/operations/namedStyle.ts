import { createWordElement } from '../ooxml/ns';
import { toError } from '../errors';
import { DocumentAST, Node } from '../ast';
import { BaseOperation, findNode } from './base';
import { applyCharacterStyle } from './style';
import { takeRevisionId } from '../ooxml/revision-ids';
import { appendInSchemaOrder, PPR_CHILD_ORDER } from '../ooxml/schema-order';

/**
 * Apply, create, change or delete a named Word style such as Heading 1 (`action: 'namedStyle'`).
 */
export interface NamedStyleOperation extends BaseOperation {
  action: 'namedStyle';
  operation: 'apply' | 'create' | 'modify' | 'delete';
  styleName: string;
  target?: string | string[]; // Required for 'apply'
  /** With a character style: the words of the paragraph that take it. */
  match?: string;
  matchAll?: boolean;
  matchCase?: boolean;
}

/** The style sheet's id for a style named by id or by display name, and its type. A name that the sheet does not have is taken without its spaces. */
/** The character style of the document that `name` means, by id or by the name with or without spaces; it throws when there is none. */
export function requireCharacterStyle(parser: StyleSheet | undefined, name: string): string {
  const { id } = findStyle(parser, name);
  const all = Array.from(parser?.getStylesDom()?.getElementsByTagName('w:style') ?? []).filter((el) => el.getAttribute('w:type') === 'character');
  const ids = all.map((el) => el.getAttribute('w:styleId') ?? '');
  const found = ids.find((d) => d.toLowerCase() === id.toLowerCase());
  if (found) return found;
  throw toError('E_VALIDATION', `'${name}' is not a character style of this document.`, `Name one of its character styles: ${ids.filter(Boolean).join(', ')}.`);
}

function findStyle(parser: StyleSheet | undefined, name: string): { id: string; type: string } {
  const compact = name.replace(/\s+/g, '');
  const declared = parser ? parser.getStyleIds() : [];
  const id = declared.find((d) => d === name) ?? declared.find((d) => String(d || '').replace(/\s+/g, '').toLowerCase() === compact.toLowerCase()) ?? compact;
  const style = Array.from(parser?.getStylesDom()?.getElementsByTagName('w:style') ?? []).find((el) => el.getAttribute('w:styleId') === id);
  return { id, type: style?.getAttribute('w:type') || 'paragraph' };
}

/** Adds `Heading1` to `Heading6` to the style sheet when it is named and missing: bold, kept with the next paragraph, at its outline level. */
function ensureHeadingStyle(styles: Document | null, name: string): void {
  const level = Number(/^heading\s*([1-6])$/i.exec(name)?.[1]);
  if (!styles || !level) return;
  const id = `Heading${level}`;
  const defined = Array.from(styles.getElementsByTagName('w:style'));
  if (defined.some((s) => s.getAttribute('w:styleId')?.toLowerCase() === id.toLowerCase() || s.getElementsByTagName('w:name')[0]?.getAttribute('w:val')?.toLowerCase() === `heading ${level}`)) return;
  const make = (tag: string, val?: string, children: Element[] = []): Element => {
    const el = createWordElement(styles, tag);
    if (val !== undefined) el.setAttribute('w:val', val);
    for (const child of children) el.appendChild(child);
    return el;
  };
  const size = String([32, 28, 26, 24, 22, 22][level - 1]);
  const style = make('w:style', undefined, [
    make('w:name', `heading ${level}`),
    make('w:basedOn', 'Normal'),
    make('w:next', 'Normal'),
    make('w:qFormat'),
    make('w:pPr', undefined, [make('w:keepNext'), make('w:outlineLvl', String(level - 1))]),
    make('w:rPr', undefined, [make('w:b'), make('w:sz', size), make('w:szCs', size)]),
  ]);
  style.setAttribute('w:type', 'paragraph');
  style.setAttribute('w:styleId', id);
  styles.documentElement.appendChild(style);
}

export interface StyleSheet {
  getStyleIds(): string[];
  getStylesDom(): Document | null;
}

export function executeNamedStyle(op: NamedStyleOperation, ast: DocumentAST, parser?: StyleSheet): void {
  if (op.operation === 'apply') {
    const targets = Array.isArray(op.target) ? op.target : (op.target ? [op.target] : []);
    for (const target of targets) {
      const targetNode: Node | undefined = findNode(ast, target);
      if (!targetNode) throw new Error(`Node ${target} not found`);

      if ((targetNode.xml as Element).tagName !== 'w:p') {
        throw toError(
          'E_VALIDATION',
          `namedStyle.apply applies a paragraph style, but '${target}' is a ${targetNode.type} node.`,
          "Target a paragraph id (see inspect_document). To style a table use action 'table'."
        );
      }

      const doc = targetNode.xml.ownerDocument;
      if (!doc) throw new Error(`Node ${target} has no owner document; cannot apply style '${op.styleName}'`);

      // A heading level that the document does not define yet is defined, so that the paragraph shows as a heading.
      ensureHeadingStyle(parser?.getStylesDom() ?? null, String(op.styleName || ''));
      // Word matches w:val against w:styleId (e.g. 'Heading1'), not the display name ('Heading 1').
      const { id: styleId, type } = findStyle(parser, String(op.styleName || ''));
      if (type === 'character') {
        applyCharacterStyle(targetNode.xml, targetNode.id, styleId, op, () => takeRevisionId(ast));
        targetNode.version += 1;
        continue;
      }
      if (type !== 'paragraph') {
        throw toError('E_VALIDATION', `'${op.styleName}' is a ${type} style, which namedStyle does not apply.`, type === 'table' ? "To style a table use action 'table'." : 'Name a paragraph or a character style.');
      }
      if (op.match !== undefined) {
        throw toError('E_VALIDATION', `'${op.styleName}' is a paragraph style, so it cannot go on the words of match.`, "Omit match to style the whole paragraph, or name a character style such as 'Strong'.");
      }

      let pPr = targetNode.xml.getElementsByTagName('w:pPr')[0];
      if (!pPr) {
        pPr = createWordElement(doc, 'w:pPr');
        targetNode.xml.insertBefore(pPr, targetNode.xml.firstChild);
      }
      
      let pStyle = pPr.getElementsByTagName('w:pStyle')[0];
      if (!pStyle) {
        pStyle = createWordElement(doc, 'w:pStyle');
        pPr.appendChild(pStyle);
      }
      pStyle.setAttribute('w:val', styleId);

      // Headings stay with the text that follows: keep them glued to the
      // next paragraph so a heading is never stranded at a page bottom.
      // Additive only (an existing keepNext is left alone) and placed in
      // schema order. The save-time typography pass keeps this invariant
      // for headings arriving through other paths.
      const headingLike =
        /^heading\s*\d/i.test(styleId) ||
        /^heading\d/i.test(styleId) ||
        /^title/i.test(styleId) ||
        /^subtitle/i.test(styleId) ||
        pPr.getElementsByTagName('w:outlineLvl').length > 0;
      if (headingLike) {
        let hasKeepNext = false;
        for (let i = 0; i < pPr.childNodes.length; i++) {
          const c = pPr.childNodes[i] as unknown as Element;
          if ((c as unknown as { nodeType?: number }).nodeType === 1 && c.tagName === 'w:keepNext') {
            hasKeepNext = true;
            break;
          }
        }
        if (!hasKeepNext) {
          appendInSchemaOrder(pPr, createWordElement(doc, 'w:keepNext'), PPR_CHILD_ORDER);
        }
      }

      targetNode.metadata.namedStyle = styleId;
      targetNode.version += 1;
    }
  } else if (op.operation === 'create' || op.operation === 'modify' || op.operation === 'delete') {
    throw new Error(`namedStyle.${op.operation} is not supported yet`);
  }
}
