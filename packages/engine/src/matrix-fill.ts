/**
 * `{{column}}` in the text of a document, for one row of data: the body, tables, text boxes, headers, footers, footnotes and endnotes.
 * A placeholder may be split over runs; the value takes the form of the run that holds its first letter. Text styled as code stays as
 * written, so a technical document keeps its examples. A value is written as it is and is not read for placeholders again.
 */
import { XMLSerializer } from '@xmldom/xmldom';
import AdmZip from './adm-zip-safe';
import { DOMParser } from './ooxml/dom-parser';
import { createWordElement } from './ooxml/ns';
import { checkZipBombCeilings } from './zip-hardening';

export const DATA_PLACEHOLDER = /\{\{\s*([A-Za-z0-9_.-]+)\s*\}\}/g;

const TEXT_PART = /^word\/(?:document|header\d*|footer\d*|footnotes|endnotes)\.xml$/i;
/** The styles that Word, Pandoc and ASTra give to code; a name that only holds the letters, such as PostalCode, is not one. */
const CODE_STYLE = /^(?:code(?:block|text|char)?|inlinecode|sourcecode|sourcetext|verbatim(?:char)?|macrotext(?:char)?|macro|htmlcode|htmlpreformatted|codesnippet)\d*$/i;
const CODE_FONT = /consolas|courier|mono(?![a-z])|menlo|monaco|fira ?code|source ?code|inconsolata|iosevka|\bhack\b|lucida console|fixedsys|terminal/i;

const property = (element: Element, properties: string, name: string): Element | undefined => {
  const holder = Array.from(element.childNodes).find((n) => (n as Element).tagName === properties) as Element | undefined;
  return Array.from(holder?.childNodes ?? []).find((n) => (n as Element).tagName === name) as Element | undefined;
};

const isCodeRun = (run: Element): boolean => {
  const fonts = property(run, 'w:rPr', 'w:rFonts');
  return CODE_STYLE.test(property(run, 'w:rPr', 'w:rStyle')?.getAttribute('w:val') ?? '') || ['w:ascii', 'w:hAnsi'].some((name) => CODE_FONT.test(fonts?.getAttribute(name) ?? ''));
};

interface Piece {
  element: Element;
  /** Where the text of the element starts in the text of its paragraph. */
  start: number;
  text: string;
}

const paragraphOf = (element: Element): Element | null => {
  let at = element.parentNode as Element | null;
  while (at && at.tagName !== 'w:p') at = at.parentNode as Element | null;
  return at;
};

/** The text of a paragraph as its reader sees it, with what is code masked, and the elements that hold it. */
function paragraphText(paragraph: Element): { text: string; pieces: Piece[] } {
  const style = property(paragraph, 'w:pPr', 'w:pStyle')?.getAttribute('w:val') ?? '';
  const pieces: Piece[] = [];
  let text = '';
  for (const element of Array.from(paragraph.getElementsByTagName('w:t')) as Element[]) {
    // A text box inside the paragraph has paragraphs of its own.
    if (paragraphOf(element) !== paragraph) continue;
    const own = element.textContent ?? '';
    const code = CODE_STYLE.test(style) || isCodeRun(element.parentNode as Element);
    pieces.push({ element, start: text.length, text: own });
    text += code ? '\u0000'.repeat(own.length) : own;
  }
  return { text, pieces };
}

/** Writes a value's line breaks and tabs as Word holds them. */
function writeText(element: Element, text: string): void {
  const doc = element.ownerDocument!;
  const run = element.parentNode!;
  for (const part of text.split(/(\r\n|\n|\r|\t)/)) {
    if (part === '') continue;
    if (part === '\t') run.insertBefore(createWordElement(doc, 'w:tab'), element);
    else if (part === '\n' || part === '\r\n' || part === '\r') run.insertBefore(createWordElement(doc, 'w:br'), element);
    else {
      const piece = createWordElement(doc, 'w:t');
      piece.setAttribute('xml:space', 'preserve');
      piece.appendChild(doc.createTextNode(part));
      run.insertBefore(piece, element);
    }
  }
  run.removeChild(element);
}

/** Calls `visit` for each text part of the package; a part is written back when `visit` says it changed. */
function eachTextPart(docx: Buffer, visit: (doc: Document) => boolean): Buffer {
  const zip = new AdmZip(docx);
  checkZipBombCeilings(zip, { sourceCompressedBytes: docx.length });
  let changed = false;
  for (const entry of zip.getEntries()) {
    if (!TEXT_PART.test(entry.entryName)) continue;
    const xml = entry.getData().toString('utf8');
    if (!xml.includes('{')) continue;
    const doc = new DOMParser().parseFromString(xml, 'text/xml') as unknown as Document;
    if (!visit(doc)) continue;
    zip.updateFile(entry.entryName, Buffer.from(new XMLSerializer().serializeToString(doc as never), 'utf8'));
    changed = true;
  }
  return changed ? zip.toBuffer() : docx;
}

/** The names that the text of the document asks for, in the order met. */
export function documentPlaceholderNames(docx: Buffer): string[] {
  const names = new Set<string>();
  eachTextPart(docx, (doc) => {
    for (const paragraph of Array.from(doc.getElementsByTagName('w:p')) as Element[]) {
      for (const match of paragraphText(paragraph).text.matchAll(DATA_PLACEHOLDER)) names.add(match[1]!);
    }
    return false;
  });
  return [...names];
}

/** The document with each `{{name}}` of its text replaced by `values[name]`. A name with no value is left as it is. */
export function fillDataPlaceholders(docx: Buffer, values: Record<string, string>): Buffer {
  return eachTextPart(docx, (doc) => {
    let changed = false;
    for (const paragraph of Array.from(doc.getElementsByTagName('w:p')) as Element[]) {
      const { text, pieces } = paragraphText(paragraph);
      const matches = [...text.matchAll(DATA_PLACEHOLDER)].filter((match) => Object.prototype.hasOwnProperty.call(values, match[1]!));
      if (matches.length === 0) continue;
      const written = new Set<Piece>();
      // From the last, so that the places of those before it stay true.
      for (const match of matches.reverse()) {
        const from = match.index;
        const to = from + match[0].length;
        // Characters that XML cannot hold are dropped from the value.
        // eslint-disable-next-line no-control-regex
        const value = values[match[1]!]!.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
        for (const piece of pieces) {
          const end = piece.start + piece.element.textContent!.length;
          if (end <= from || piece.start >= to) continue;
          const own = piece.element.textContent!;
          const first = piece.start <= from;
          const next = own.slice(0, Math.max(0, from - piece.start)) + (first ? value : '') + own.slice(Math.max(0, to - piece.start));
          piece.element.textContent = next;
          piece.element.setAttribute('xml:space', 'preserve');
          written.add(piece);
        }
      }
      for (const piece of written) {
        const now = piece.element.textContent!;
        if (/[\r\n\t]/.test(now)) writeText(piece.element, now);
      }
      changed = true;
    }
    return changed;
  });
}
