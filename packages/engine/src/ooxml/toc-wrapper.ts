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
