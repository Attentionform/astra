/**
 * `insert` of a paragraph or a table inside a table cell, named by the cell address (`t_001:r2c3`, or `:p<n>` for one of its paragraphs).
 *
 * The insert runs on a view of that one cell, with the same executor and rules as in the body; a table takes the width of the cell. Without `:p`,
 * `after` (the default) is the end of the cell and `before` its start. A cell always ends with a paragraph, as Word requires.
 */
import type { DocumentAST, Node } from '../ast';
import { toError } from '../errors';
import { createWordElement } from '../ooxml/ns';
import { visibleText } from '../ooxml/paragraph-text';
import { findNode, parseCellAddress } from './base';
import type { BaseOperation } from './base';

const elements = (parent: Element): Element[] => Array.from(parent.childNodes).filter((n): n is Element => n.nodeType === 1);
const block = (el: Element): boolean => el.tagName === 'w:p' || el.tagName === 'w:tbl' || el.tagName === 'w:sdt';

/** The width in twips that a table in this cell can use: the cell's width less the side margins that Word gives a cell. */
function roomIn(tc: Element): number | undefined {
  const tcW = tc.getElementsByTagName('w:tcW')[0];
  if (!tcW || (tcW.getAttribute('w:type') ?? 'dxa') !== 'dxa') return undefined;
  const width = Number(tcW.getAttribute('w:w'));
  return width > 216 ? width - 216 : undefined;
}

/** Each paragraph of a cell, the address an edit takes for it. */
const paragraphsOf = (tc: Element): Element[] => Array.from(tc.getElementsByTagName('w:p')).filter((p) => {
  let node = p.parentNode as Element | null;
  while (node && node.tagName !== 'w:tc') node = node.parentNode as Element | null;
  return node === tc;
});

/**
 * Runs an insert whose anchor is a cell address. Returns null when the anchor is not one (the insert goes the usual way).
 */
export function runInsertInCell(op: BaseOperation, ast: DocumentAST, execute: (view: DocumentAST, call: BaseOperation) => unknown): { warnings: string[]; revisionIds?: number[] } | null {
  const fields = op as BaseOperation & { anchor?: unknown; position?: unknown; type?: unknown; id?: unknown; params?: Record<string, unknown> };
  const anchor = fields.anchor ?? fields.params?.['anchor'];
  const address = parseCellAddress(anchor);
  if (!address) return null;
  const tableNode = findNode(ast, address.tableId);
  if (!tableNode || tableNode.type !== 'table') return null;
  const type = String(fields.type ?? fields.params?.['type'] ?? 'paragraph');
  if (type !== 'paragraph' && type !== 'table') {
    throw toError('E_VALIDATION', `a cell takes a paragraph or a table from insert, not '${type}'`, "use type 'paragraph' or 'table', or anchor in the body.");
  }
  if (fields.id !== undefined || fields.params?.['id'] !== undefined) {
    throw toError('E_VALIDATION', 'what is inserted in a cell is named by its cell address, so it takes no id', `omit id; a later operation names it as ${address.tableId}:r${address.row}c${address.col}:p<n>.`);
  }
  // Resolving the first, or the named, paragraph checks the address and finds the cell.
  const paragraph = findNode(ast, `${address.tableId}:r${address.row}c${address.col}:p${address.para ?? 1}`)!.xml as Element;
  let holder = paragraph;
  while ((holder.parentNode as Element).tagName !== 'w:tc') holder = holder.parentNode as Element;
  const tc = holder.parentNode as Element;
  const position = (fields.position ?? fields.params?.['position'] ?? 'after') === 'before' ? 'before' : 'after';
  const blocks = elements(tc).filter(block);
  const reference = address.para !== undefined ? holder : position === 'before' ? blocks[0] : blocks[blocks.length - 1];

  const refId = 'cell_anchor';
  const standIn = {
    id: refId,
    type: reference.tagName === 'w:tbl' ? 'table' : 'paragraph',
    xml: reference,
    metadata: { text: visibleText(reference), hasCitation: false, hasComment: false, hasBookmark: false, hasTrackedChanges: false, hasEquation: false, hasField: false, hasImage: false, hasHyperlink: false },
    version: 1,
    checksum: '',
  } as Node;
  const section = ast.sections.find((s) => s.nodes.includes(tableNode)) ?? ast.sections[0];
  const room = roomIn(tc);
  const view: DocumentAST = {
    ...ast,
    sections: [{ ...section, nodes: [standIn], ...(room !== undefined ? { pageSetup: { pageWidthTwips: room, pageHeightTwips: 15840, marginLeft: 0, marginRight: 0 } as never } : {}) }],
  };
  const before = new Set(paragraphsOf(tc));
  const call = { ...(op as unknown as Record<string, unknown>), anchor: refId, position } as unknown as BaseOperation;
  if (fields.params) (call as unknown as { params: Record<string, unknown> }).params = { ...fields.params, anchor: refId, position };
  const outcome = execute(view, call) as { warnings?: string[]; revisionIds?: number[] } | void;
  // The view is a copy: the revision ids it handed out are taken for the whole document.
  ast.nextChangeId = view.nextChangeId;
  for (const el of Array.from(tc.getElementsByTagName('*'))) el.removeAttribute('data-astra-id');
  const last = elements(tc).filter(block).pop();
  if (!last || last.tagName === 'w:tbl') tc.appendChild(createWordElement(tc.ownerDocument!, 'w:p'));
  tableNode.version += 1;
  tableNode.metadata.text = visibleText(tableNode.xml as Element);

  const now = paragraphsOf(tc);
  const added = now.map((p, i) => (before.has(p) || visibleText(p) === '' ? 0 : i + 1)).filter((n) => n > 0);
  const where = `${address.tableId}:r${address.row}c${address.col}`;
  const warnings = [...((outcome && outcome.warnings) || [])];
  if (type === 'paragraph' && added.length > 0) warnings.push(`New paragraph${added.length === 1 ? '' : 's'} in the cell: ${added.map((n) => `${where}:p${n}`).join(', ')}.`);
  return { warnings, ...(outcome && outcome.revisionIds?.length ? { revisionIds: outcome.revisionIds } : {}) };
}
