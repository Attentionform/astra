/**
 * The relationships of a part and the content types of the package, read and added to by structure. Another program may write either
 * file with a self-closing root, single quotes or a namespace prefix, which a search of the text does not see.
 */
import { XMLSerializer } from '@xmldom/xmldom';
import { DOMParser } from './dom-parser';
import { createRelationshipElement, relationshipElements } from './relationships-dom';
import { assertNoXxe } from './xxe-guard';

export interface PackageRelationship {
  id: string;
  type: string;
  target: string;
}

const parse = (xml: string, part: string): Document => {
  assertNoXxe(xml, part);
  return new DOMParser().parseFromString(xml, 'text/xml') as unknown as Document;
};
const serialize = (doc: Document): string => new XMLSerializer().serializeToString(doc as never);

export function readRelationships(xml: string, part: string): PackageRelationship[] {
  return relationshipElements(parse(xml, part)).map((element) => ({
    id: element.getAttribute('Id') ?? '',
    type: element.getAttribute('Type') ?? '',
    target: element.getAttribute('Target') ?? '',
  }));
}

export function addRelationshipEntry(xml: string, part: string, { id, type, target }: PackageRelationship): string {
  const doc = parse(xml, part);
  const element = createRelationshipElement(doc);
  element.setAttribute('Id', id);
  element.setAttribute('Type', type);
  element.setAttribute('Target', target);
  doc.documentElement.appendChild(element);
  return serialize(doc);
}

/** Names the content type of a part. A part that has one already keeps the single entry, with this type. */
export function withContentTypeOverride(xml: string, partName: string, contentType: string): string {
  const doc = parse(xml, '[Content_Types].xml');
  const root = doc.documentElement;
  let element = Array.from(root.getElementsByTagNameNS('*', 'Override')).find((entry) => entry.getAttribute('PartName') === partName);
  if (!element) {
    element = doc.createElementNS(root.namespaceURI, root.prefix ? `${root.prefix}:Override` : 'Override');
    element.setAttribute('PartName', partName);
    root.appendChild(element);
  }
  element.setAttribute('ContentType', contentType);
  return serialize(doc);
}
