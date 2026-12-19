/**
 * Writing word/settings.xml, which holds the switches of the whole document. A file from another program may lack the part.
 */
import { XMLSerializer } from '@xmldom/xmldom';
import type { DocumentAST } from '../ast';
import { toError } from '../errors';
import { RelationshipsManipulator } from '../manipulators/relationships';
import { DOMParser } from '../ooxml/dom-parser';
import { createWordElement } from '../ooxml/ns';
import { addRelationshipEntry, readRelationships, withContentTypeOverride } from '../ooxml/package-entries';
import { SETTINGS_CHILD_ORDER, sortChildrenBySchema } from '../ooxml/schema-order';
import { SETTINGS_PART } from '../ooxml/settings';
import { assertNoXxe } from '../ooxml/xxe-guard';
import type { DocxParser } from '../parser';

export interface SettingsSwitches {
  mirrorMargins?: boolean;
  gutterAtTop?: boolean;
  hyphenation?: boolean;
  evenAndOddHeaders?: boolean;
}

const TAGS: Record<keyof SettingsSwitches, string> = {
  mirrorMargins: 'w:mirrorMargins',
  gutterAtTop: 'w:gutterAtTop',
  hyphenation: 'w:autoHyphenation',
  evenAndOddHeaders: 'w:evenAndOddHeaders',
};

export const EMPTY_SETTINGS = '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>';

/** Sets the given switches, and makes the part when the file has none. */
export function writeSettings(parser: DocxParser, ast: DocumentAST, changes: SettingsSwitches): void {
  const zip = parser.getZipAdapter();
  const raw = zip.readTextOrNull(SETTINGS_PART) || EMPTY_SETTINGS;
  assertNoXxe(raw, SETTINGS_PART);
  const doc = new DOMParser().parseFromString(raw, 'text/xml') as unknown as Document;
  const root = doc.documentElement as unknown as Element;
  if (!root || root.tagName !== 'w:settings') {
    throw toError('E_VALIDATION', 'word/settings.xml cannot be read: its root is not w:settings', 'restore word/settings.xml from a clean copy of the file');
  }
  for (const [name, on] of Object.entries(changes) as Array<[keyof SettingsSwitches, boolean | undefined]>) {
    if (on === undefined) continue;
    const tag = TAGS[name];
    const existing = Array.from(root.childNodes).filter((c) => c.nodeType === 1 && (c as Element).tagName === tag) as Element[];
    for (const e of existing) root.removeChild(e);
    if (on) root.appendChild(createWordElement(doc, tag));
  }
  sortChildrenBySchema(root, SETTINGS_CHILD_ORDER);
  zip.writeText(SETTINGS_PART, new XMLSerializer().serializeToString(doc as never));
  registerSettingsPart(parser, ast);
}

/** A settings part needs its relationship and its content type, or no program reads it. A file can lack either. */
export function registerSettingsPart(parser: DocxParser, ast: DocumentAST): void {
  const type = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings';
  const zip = parser.getZipAdapter();
  // Written into the package, not only the tree: a document saves without reading the tree's relationships again.
  const types = zip.readTextOrNull('[Content_Types].xml');
  if (types !== null) zip.writeText('[Content_Types].xml', withContentTypeOverride(types, '/word/settings.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml'));
  const known = Object.entries(ast.relationships).find(([, relationship]) => relationship.type === type)?.[0];
  const id = known ?? new RelationshipsManipulator(ast).addRelationship(type, 'settings.xml');
  const path = 'word/_rels/document.xml.rels';
  const rels = zip.readTextOrNull(path);
  if (rels !== null && !readRelationships(rels, path).some((relationship) => relationship.type === type)) {
    zip.writeText(path, addRelationshipEntry(rels, path, { id, type, target: 'settings.xml' }));
  }
}
