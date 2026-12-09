import * as crypto from 'crypto';
import type { Node } from '../ast';
import { createWordElement } from './ns';

/**
 * The block-level content control that Word puts around a table of contents it inserts from its gallery
 * (`w:docPartGallery` "Table of Contents"). The title and the entries are its content.
 */
export function tocWrapper(doc: Document, nodes: readonly Node[]): Element {
  const sdt = createWordElement(doc, 'w:sdt');
  const sdtPr = createWordElement(doc, 'w:sdtPr');
  const id = createWordElement(doc, 'w:id');
  // A 31-bit id from what the table says, so the same table gives the same bytes.
  const digest = crypto.createHash('sha256').update(nodes.map((n) => n.xml.textContent ?? '').join('\n')).digest();
  id.setAttribute('w:val', String(digest.readUInt32BE(0) & 0x7fffffff));
  sdtPr.appendChild(id);
  const docPartObj = createWordElement(doc, 'w:docPartObj');
  const gallery = createWordElement(doc, 'w:docPartGallery');
  gallery.setAttribute('w:val', 'Table of Contents');
  docPartObj.appendChild(gallery);
  docPartObj.appendChild(createWordElement(doc, 'w:docPartUnique'));
  sdtPr.appendChild(docPartObj);
  sdt.appendChild(sdtPr);
  const content = createWordElement(doc, 'w:sdtContent');
  for (const node of nodes) content.appendChild(node.xml);
  sdt.appendChild(content);
  return sdt;
}

const isElement = (n: globalThis.Node | null): n is Element => n !== null && n.nodeType === 1;
const elementChildren = (el: Element): Element[] => Array.from(el.childNodes).filter(isElement);

/** The table-of-contents control that `el` is a direct child of the content of, or null. */
export function tocControlOf(el: Element): Element | null {
  const content = el.parentNode as Element | null;
  if (!isElement(content) || content.nodeName !== 'w:sdtContent') return null;
  const sdt = content.parentNode as Element | null;
  if (!isElement(sdt) || sdt.nodeName !== 'w:sdt') return null;
  const gallery = sdt.getElementsByTagName('w:docPartGallery')[0];
  return gallery && gallery.getAttribute('w:val') === 'Table of Contents' ? sdt : null;
}

/**
 * Where a block placed `before` or `after` the element `anchor` goes in the document. A paragraph of a table of contents is inside the control that Word updates as
 * a whole, so a block placed before the first or after the last paragraph goes before or after the control, and a block between two paragraphs is refused:
 * Word would drop it at the next update. For any other element the anchor is returned as it is.
 */
export function blockPlacementAnchor(anchor: Element, position: 'before' | 'after', anchorId: string): Element {
  const sdt = tocControlOf(anchor);
  if (!sdt) return anchor;
  const items = elementChildren(anchor.parentNode as Element);
  const edge = position === 'before' ? items[0] : items[items.length - 1];
  if (edge === anchor) return sdt;
  throw new Error(
    `E_VALIDATION: Cannot insert ${position} '${anchorId}': it is inside a table of contents, which Word rewrites as a whole when it updates, so anything placed between its paragraphs is lost. ` +
      `Remedy: anchor on the table of contents' first paragraph with position 'before', or its last paragraph with position 'after', or on the paragraph next to the table of contents.`
  );
}

/** Removes `el`, and the table-of-contents control that it leaves with no paragraph. */
export function removeFromToc(el: Element): void {
  const sdt = tocControlOf(el);
  el.parentNode?.removeChild(el);
  if (sdt && elementChildren(sdt.getElementsByTagName('w:sdtContent')[0]).length === 0) sdt.parentNode?.removeChild(sdt);
}
