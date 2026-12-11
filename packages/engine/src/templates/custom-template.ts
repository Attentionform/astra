/**
 * A Word file as a template: `.docx`, `.dotx` (a Word template), `.docm` and `.dotm` (the same with macros). The file is only read. The new document
 * is the content of the file with its own styles, margins, headers and colours; it is retyped as a document (a `.dotx` is a template by its content
 * type, and a document made from one must not be), and it is stamped with the time it is made and the author that the caller names.
 */

const DOCUMENT_MAIN = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const TEMPLATE_MAIN = 'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml';
const MACRO_DOCUMENT_MAIN = 'application/vnd.ms-word.document.macroEnabled.main+xml';
const MACRO_TEMPLATE_MAIN = 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml';

/** The file extensions that make a value a template file. */
export const TEMPLATE_FILE_EXTENSION = /\.(docx|dotx|docm|dotm)$/i;

/**
 * Whether `--template` / `template` names a file. A value that ends in `.docx`, `.dotx`, `.docm` or `.dotm`, or holds a `/` or a `\`, is a file; any
 * other value is the name of a built-in template. A typo in a built-in name (`reprot`) is therefore still a name, and gets the did-you-mean.
 */
export function isTemplateFileRef(value: string): boolean {
  return TEMPLATE_FILE_EXTENSION.test(value.trim()) || /[\\/]/.test(value);
}

/** Whether the file name is one of the two macro-enabled types. */
export function isMacroTemplateName(value: string): boolean {
  return /\.(docm|dotm)$/i.test(value.trim());
}

/**
 * The content types with the main part retyped as a document: a template becomes a document, and a macro-enabled template a macro-enabled document
 * (when the macros are kept) or a plain document (when they were removed).
 */
export function retypeMainPartAsDocument(contentTypes: string, macrosKept: boolean): string {
  const target = macrosKept ? MACRO_DOCUMENT_MAIN : DOCUMENT_MAIN;
  return contentTypes
    .replace(MACRO_TEMPLATE_MAIN, target)
    .replace(MACRO_DOCUMENT_MAIN, target)
    .replace(TEMPLATE_MAIN, target);
}

/** The property that says a document came from one of ASTra's built-in templates. A file used as a template is not one, so compose appends to it. */
export function withoutBuiltInTemplateMarker(custom: string): string {
  return custom.replace(/<property\b[^>]*\bname="AstraTemplate"[^>]*>\s*<vt:lpwstr>[^<]*<\/vt:lpwstr>\s*<\/property>/, '');
}

/** The note that goes with a document made from a file: Markdown is added after what the file holds. */
export const TEMPLATE_CUSTOM_NOTE =
  'TEMPLATE_CUSTOM: this document is made from a Word file, so Markdown composed onto it is appended after its content and nothing of the file is replaced. ' +
  'Fill its own placeholders with batch: replace (compose and inspect list the placeholders it finds).';

const isoNoMillis = (at: Date): string => at.toISOString().replace(/\.\d{3}Z$/, 'Z');

/**
 * The core properties with the dates set to `at`, and the creator and last editor set to `author` when one is given. The title, subject and the rest
 * stay as the template has them. A file without core properties gets a small part.
 */
export function restampCoreProperties(core: string | null, at: Date, author: string | undefined): string {
  const stamp = isoNoMillis(at);
  const esc = (v: string): string => v.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  if (!core) {
    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" ' +
      'xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      (author ? `<dc:creator>${esc(author)}</dc:creator><cp:lastModifiedBy>${esc(author)}</cp:lastModifiedBy>` : '') +
      `<dcterms:created xsi:type="dcterms:W3CDTF">${stamp}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${stamp}</dcterms:modified>` +
      '</cp:coreProperties>'
    );
  }
  const setTag = (xml: string, tag: string, value: string, attrs: string): string => {
    const re = new RegExp(`<${tag}\\b[^>]*?(?:/>|>[^]*?</${tag}>)`);
    const next = `<${tag}${attrs}>${value}</${tag}>`;
    if (re.test(xml)) return xml.replace(re, next);
    return xml.replace(/<\/cp:coreProperties>\s*$/, `${next}</cp:coreProperties>`);
  };
  let xml = core;
  // The date elements carry xsi:type, so the namespace has to be declared on the root.
  if (!/\bxmlns:xsi=/.test(xml)) xml = xml.replace(/<cp:coreProperties\b/, '<cp:coreProperties xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"');
  if (!/\bxmlns:dcterms=/.test(xml)) xml = xml.replace(/<cp:coreProperties\b/, '<cp:coreProperties xmlns:dcterms="http://purl.org/dc/terms/"');
  if (!/\bxmlns:dc=/.test(xml)) xml = xml.replace(/<cp:coreProperties\b/, '<cp:coreProperties xmlns:dc="http://purl.org/dc/elements/1.1/"');
  xml = setTag(xml, 'dcterms:created', stamp, ' xsi:type="dcterms:W3CDTF"');
  xml = setTag(xml, 'dcterms:modified', stamp, ' xsi:type="dcterms:W3CDTF"');
  if (author) {
    xml = setTag(xml, 'dc:creator', esc(author), '');
    xml = setTag(xml, 'cp:lastModifiedBy', esc(author), '');
  }
  // The revision count of the old file does not belong to the new document.
  xml = xml.replace(/<cp:revision>[^<]*<\/cp:revision>/, '<cp:revision>1</cp:revision>');
  return xml;
}
