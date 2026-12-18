// How a document numbers its equations and names what it cites, kept in a document variable so that it travels with the file.
import { XMLSerializer } from '@xmldom/xmldom';
import { DOMParser } from '../ooxml/dom-parser';
import { createWordElement } from '../ooxml/ns';
import { appendInSchemaOrder, SETTINGS_CHILD_ORDER } from '../ooxml/schema-order';
import { toError } from '../errors';
import type { DocxParser } from '../parser';
import type { DocumentAST } from '../ast';
import { assertNoXxe } from '../ooxml/xxe-guard';
import { RelationshipsManipulator } from '../manipulators/relationships';

const VARIABLE = 'astra.numbering';
const FORMAT = /^([^{}]{0,10})(?:\{chapter\}([.\-:–]))?\{n\}([^{}]{0,10})$/;

export interface NumberingSettings {
  /** `({n})`, `[{n}]`, `{n}` or with the number of the heading, `({chapter}.{n})`. */
  equationFormat: string;
  restart: 'none' | 'heading1' | 'heading2';
  /** The words that `format: 'full'` references begin with. */
  prefixes: { eq: string; fig: string; tab: string; sec: string };
}

export const DEFAULT_NUMBERING: NumberingSettings = { equationFormat: '({n})', restart: 'none', prefixes: { eq: 'Eq.', fig: 'Figure', tab: 'Table', sec: 'Section' } };

export function formatParts(format: string): { open: string; separator?: string; close: string } {
  const match = FORMAT.exec(format);
  if (!match) throw toError('E_VALIDATION', `'${format.slice(0, 40)}' is not an equation number format`, "write {n} once, with up to 10 characters on each side: '({n})', '[{n}]', '({chapter}.{n})'.");
  return { open: match[1], ...(match[2] === undefined ? {} : { separator: match[2] }), close: match[3] };
}

export function readNumberingSettings(parser: DocxParser | undefined): NumberingSettings {
  const xml = parser?.getZipAdapter().readTextOrNull('word/settings.xml');
  if (!xml?.includes(VARIABLE)) return DEFAULT_NUMBERING;
  const variables = new DOMParser().parseFromString(xml, 'text/xml').getElementsByTagName('w:docVar');
  const found = Array.from(variables).find((v) => v.getAttribute('w:name') === VARIABLE)?.getAttribute('w:val');
  if (!found) return DEFAULT_NUMBERING;
  try {
    const stored = JSON.parse(found) as Partial<NumberingSettings>;
    const settings = { ...DEFAULT_NUMBERING, ...stored, prefixes: { ...DEFAULT_NUMBERING.prefixes, ...stored.prefixes } };
    formatParts(settings.equationFormat);
    return settings;
  } catch {
    return DEFAULT_NUMBERING;
  }
}

export function writeNumberingSettings(parser: DocxParser, settings: NumberingSettings, ast: DocumentAST): void {
  const zip = parser.getZipAdapter();
  const existing = zip.readTextOrNull('word/settings.xml');
  const xml = existing ?? '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>';
  assertNoXxe(xml, 'word/settings.xml');
  const doc = new DOMParser().parseFromString(xml, 'text/xml');
  const root = doc.documentElement as unknown as Element;
  let variables = doc.getElementsByTagName('w:docVars')[0] as unknown as Element | undefined;
  if (!variables) {
    variables = createWordElement(doc as unknown as Document, 'w:docVars');
    appendInSchemaOrder(root, variables, SETTINGS_CHILD_ORDER);
  }
  let variable = Array.from(variables.getElementsByTagName('w:docVar')).find((v) => v.getAttribute('w:name') === VARIABLE);
  if (!variable) {
    variable = createWordElement(doc as unknown as Document, 'w:docVar');
    variable.setAttribute('w:name', VARIABLE);
    variables.appendChild(variable);
  }
  variable.setAttribute('w:val', JSON.stringify(settings));
  zip.writeText('word/settings.xml', new XMLSerializer().serializeToString(doc));
  registerSettingsPart(parser, ast);
}

/** A settings part needs its relationship and its content type, or no program reads it. A file can lack either. */
function registerSettingsPart(parser: DocxParser, ast: DocumentAST): void {
  const type = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings';
  const zip = parser.getZipAdapter();
  // Written into the package, not only the tree: a document saves without reading the tree's relationships again.
  const add = (path: string, has: string, end: string, element: string): void => {
    const xml = zip.readTextOrNull(path);
    if (xml === null || xml.includes(has)) return;
    assertNoXxe(xml, path);
    zip.writeText(path, xml.replace(end, `${element}${end}`));
  };
  add('[Content_Types].xml', 'PartName="/word/settings.xml"', '</Types>', '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>');
  const known = Object.entries(ast.relationships).find(([, relationship]) => relationship.type === type)?.[0];
  const id = known ?? new RelationshipsManipulator(ast).addRelationship(type, 'settings.xml');
  add('word/_rels/document.xml.rels', `Type="${type}"`, '</Relationships>', `<Relationship Id="${id}" Type="${type}" Target="settings.xml"/>`);
}
