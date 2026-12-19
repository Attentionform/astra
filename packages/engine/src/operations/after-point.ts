/**
 * Where an insert after a block goes. "After X" means right after X and after what was inserted after X before, so that a run of inserts on one
 * anchor keeps its order, a section break in the run included. The earlier inserts are followed only while they stand one after the other in the
 * document. A table takes its below-caption with it.
 *
 * An insert at `end` or `start` is not an insert after the block that happens to be there, so it is not remembered.
 *
 * A paragraph with text can carry a section break itself. "After" such a paragraph is still in its section, so before the insert runs the break
 * moves to a paragraph of its own behind it. An empty paragraph with a break is the break: what goes after it starts the next section.
 */
import { toError } from '../errors';
import { XMLSerializer } from '@xmldom/xmldom';
import { calculateNodeChecksumSync, type DocumentAST, type Node, type Section } from '../ast';
import { createWordElement } from '../ooxml/ns';
import { endsSection, insertIntoSection } from '../parser/sections';

/** The operations (or their `params`) whose anchor was `end` or `start` and was replaced by the id of a block. */
export const anchoredByAlias = new WeakSet<object>();

/** The blocks that were inserted after a node, kept on the node while the session lasts. */
interface Host {
  _insertedAfter?: Node[];
}

const isCaption = (node: Node): boolean => (node.metadata as { isCaption?: boolean } | undefined)?.isCaption === true;

const nextElement = (el: Element): Element | null => {
  let sib = el.nextSibling;
  while (sib && sib.nodeType !== 1) sib = sib.nextSibling;
  return sib as Element | null;
};

/** The last block that goes before the new content, as a node of the model and as its element. `from` is the element of `anchor` that new content follows. */
export function appendPoint(ast: DocumentAST, anchor: Node, from: Element = anchor.xml as Element, captionOf: (node: Node) => boolean = isCaption): { node: Node; xml: Element } {
  const earlier = new Map((((anchor as unknown as Host)._insertedAfter) ?? []).map((n) => [n.xml as Element, n]));
  // Every block by its element. Built only when an element that follows can matter: most inserts follow the last block,
  // and building it for each of them cost the square of the document.
  let map: Map<Element, Node> | null = null;
  const all = (): Map<Element, Node> => (map ??= new Map(ast.sections.flatMap((s: Section) => s.nodes).map((n: Node) => [n.xml as Element, n])));
  let node = anchor;
  let xml = from;
  for (let next = nextElement(xml); next; next = nextElement(xml)) {
    const below = xml.tagName === 'w:tbl' ? all().get(next) : undefined;
    const found = below && captionOf(below) ? below : earlier.has(next) && all().has(next) ? earlier.get(next) : undefined;
    if (!found) break;
    node = found;
    xml = next;
  }
  return { node, xml };
}

/**
 * The refusal for an `anchor` that names no block of the body: a mistyped id, or a paragraph of a table cell, a header or a footnote.
 * Adding at the end instead would report success for content in the wrong place.
 */
export function anchorNotFound(anchor: string): Error {
  return toError(
    'E_NOT_FOUND',
    `Anchor node '${anchor}' not found in document`,
    "re-read the ids with inspect_document; an anchor is a block of the body (a paragraph, table or chart outside table cells, headers and footnotes), or 'start' or 'end'"
  );
}

/** True when the operation asked for the end or the start of the document rather than naming a block. */
export function askedForAnEnd(op: object): boolean {
  const params = (op as { params?: unknown }).params;
  return anchoredByAlias.has(op) || (typeof params === 'object' && params !== null && anchoredByAlias.has(params));
}

/** Remembers that `created` went after `anchor`, unless the operation asked for the end or the start of the document. */
export function rememberAfter(anchor: Node, created: Node[], op: object): void {
  if (askedForAnEnd(op)) return;
  const host = anchor as unknown as Host;
  host._insertedAfter = [...(host._insertedAfter ?? []), ...created];
}

/** A paragraph that shows something: text, a picture, a break or a field, rather than only its mark. */
const hasContent = (p: Element): boolean => ['w:t', 'w:drawing', 'w:pict', 'w:object', 'w:br', 'w:tab', 'w:sym', 'w:instrText', 'w:delText'].some((tag) => p.getElementsByTagName(tag).length > 0);

/** The operations that put new blocks after their `anchor`. */
function addsAfterAnchor(op: Record<string, unknown>): boolean {
  if (op.action === 'insert') return op.type !== 'sectionBreak';
  if (op.action === 'callout' || op.action === 'equation' || op.action === 'move') return true;
  if (op.action === 'chart' || op.action === 'image') return op.operation === undefined || op.operation === 'insert';
  return op.action === 'field' && (op.operation === 'insertTOC' || op.operation === 'insertPageNumber');
}

/**
 * Before an operation adds blocks after a paragraph that has text and carries a section break, moves the break to a paragraph of its own behind
 * it, so that the new blocks are in the section of their anchor. The new paragraph takes no visible room. `makeId` gives it its id.
 */
export function keepInAnchorSection(ast: DocumentAST, op: object, makeId: (holder: Element) => string): void {
  const fields = op as Record<string, unknown>;
  const params = (typeof fields.params === 'object' && fields.params !== null ? fields.params : {}) as Record<string, unknown>;
  const anchor = fields.anchor ?? params.anchor;
  if (typeof anchor !== 'string' || anchor === 'default' || askedForAnEnd(op) || (fields.position ?? params.position) === 'before' || !addsAfterAnchor(fields)) return;
  let section: Section | undefined;
  let index = -1;
  for (const s of ast.sections) {
    index = s.nodes.findIndex((n: Node) => n.id === anchor);
    if (index === -1) continue;
    section = s;
    break;
  }
  const node = section?.nodes[index];
  const xml = node?.xml as Element | undefined;
  if (!section || !node || !xml || xml.tagName !== 'w:p' || !endsSection(xml) || !hasContent(xml)) return;
  const doc = xml.ownerDocument as Document;
  const sectPr = xml.getElementsByTagName('w:sectPr')[0];
  sectPr.parentNode?.removeChild(sectPr);
  const holder = createWordElement(doc, 'w:p');
  const pPr = createWordElement(doc, 'w:pPr');
  const spacing = createWordElement(doc, 'w:spacing');
  for (const [name, value] of [['w:before', '0'], ['w:after', '0'], ['w:line', '20'], ['w:lineRule', 'exact']]) spacing.setAttribute(name, value);
  pPr.appendChild(spacing);
  pPr.appendChild(sectPr);
  holder.appendChild(pPr);
  const id = makeId(holder);
  xml.parentNode?.insertBefore(holder, xml.nextSibling);
  const carrier = { id, type: 'paragraph', xml: holder, metadata: { text: '' }, version: 1, checksum: calculateNodeChecksumSync(new XMLSerializer().serializeToString(holder)) } as unknown as Node;
  insertIntoSection(ast.sections, section, index + 1, [carrier]);
}
