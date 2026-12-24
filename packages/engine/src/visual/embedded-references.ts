/**
 * What a renderer reads through a part of the package that is not OOXML: the pictures and styles an SVG names, and the pictures of a page
 * that is imported as a chunk. Only a `#` fragment of the same picture and a raster picture written into the address are read; anything
 * else can name a file of this computer.
 */
import * as zlib from 'zlib';
import { DOMParser } from '@xmldom/xmldom';

/** A picture that draws nothing, in place of one that names something outside itself. */
export const BLANK_SVG = '<svg xmlns="http://www.w3.org/2000/svg" width="1" height="1"/>';
const MAX_SVG_BYTES = 32 * 1024 * 1024;

const isGzip = (data: Buffer): boolean => data.length > 2 && data[0] === 0x1f && data[1] === 0x8b;
/**
 * Whether an address is read without reading anything else: nothing, a `#` fragment of the same picture, or data written into the address
 * that is not markup (a raster picture, a font). Markup there could itself name a file, whatever type the address claims.
 */
function inside(address: string): boolean {
  if (address === '' || address.startsWith('#')) return true;
  const data = /^data:([^,]*),/i.exec(address);
  if (data === null || /svg|xml|html/i.test(data[1]!)) return false;
  const body = address.slice(data[0].length);
  let bytes: Buffer;
  try {
    bytes = /;\s*base64\b/i.test(data[1]!) ? Buffer.from(body, 'base64') : Buffer.from(decodeURIComponent(body), 'utf8');
  } catch {
    return false;
  }
  return !isGzip(bytes) && !textOfBytes(bytes).trimStart().startsWith('<');
}

function textOfBytes(data: Buffer): string {
  // UTF-32 read as UTF-16 or UTF-8 has NULs beside every letter, and its mark reads as no character.
  return decodedText(data).replace(/[\0\uFFFD]/g, '');
}

function decodedText(data: Buffer): string {
  const even = () => data.subarray(0, data.length - (data.length % 2));
  // UTF-16 is read with or without its mark: a NUL beside the first byte tells which half comes first.
  if ((data[0] === 0xff && data[1] === 0xfe) || (data[1] === 0 && data[0] !== 0)) return even().toString('utf16le').replace(/^\uFEFF/, '');
  if ((data[0] === 0xfe && data[1] === 0xff) || (data[0] === 0 && data[1] !== 0)) return Buffer.from(even()).swap16().toString('utf16le').replace(/^\uFEFF/, '');
  return data.toString('utf8').replace(/^\uFEFF/, '');
}

/** A document type that only names the public definition of SVG declares nothing of its own. */
const PLAIN_DOCTYPE = /<!DOCTYPE\s+svg(?:\s+PUBLIC\s+(["'])-\/\/W3C\/\/DTD SVG[^"'<>]*\1\s+(["'])https?:\/\/www\.w3\.org\/[^"'<>]*\2)?\s*>/i;

/** Whether the first element of a text is `svg`: what stands before it (declarations, comments, a document type) is passed over. */
function isSvg(text: string): boolean {
  let rest = text;
  for (;;) {
    rest = rest.replace(/^\s+/, '');
    const before = /^(?:<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<!DOCTYPE(?:[^[>]|\[[\s\S]*?\])*>)/i.exec(rest);
    if (!before) return /^<(?:[\w.-]+:)?svg[\s>/]/.test(rest);
    rest = rest.slice(before[0].length);
  }
}

/** Whether a style sheet, or a style attribute, reads anything from outside the picture. A CSS escape can spell any of it, so it counts. */
const styleReachesOut = (css: string): boolean =>
  css.includes('\\') || /@import/i.test(css) || [...css.matchAll(/url\s*\(\s*(['"]?)([^'")]*)\1/gi)].some((match) => !inside(match[2]!.trim()));

/** Whether an SVG names anything outside itself. One that cannot be read as XML counts, for a renderer may still read it. */
function svgReachesOut(whole: string): boolean {
  const text = whole.replace(PLAIN_DOCTYPE, '');
  if (/<!DOCTYPE|<!ENTITY|<\?xml-stylesheet/i.test(text)) return true;
  const problems: string[] = [];
  const report = (problem: unknown) => void problems.push(String(problem));
  const doc = new DOMParser({ errorHandler: { warning: report, error: report, fatalError: report } }).parseFromString(text, 'text/xml');
  if (problems.length > 0 || !doc?.documentElement) return true;
  const all = doc.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const element = all.item(i)!;
    if (element.localName === 'style' && styleReachesOut(element.textContent ?? '')) return true;
    for (let j = 0; j < element.attributes.length; j++) {
      const attribute = element.attributes.item(j)!;
      const name = attribute.localName ?? attribute.name.split(':').pop();
      if (name === 'href' || name === 'src') {
        // The address of a link is followed on a click only, and nothing is read from it to draw the picture.
        if (element.localName !== 'a' && !inside(attribute.value.trim())) return true;
      } else if (/url\s*\(|@import/i.test(attribute.value) && styleReachesOut(attribute.value)) return true;
    }
  }
  return false;
}

/** The part to render in place of this one, when it is an SVG picture that reaches outside itself; null when it may stay. */
export function cleanSvgPart(data: Buffer): Buffer | null {
  let bytes = data;
  if (isGzip(data)) {
    try {
      bytes = zlib.gunzipSync(data, { maxOutputLength: MAX_SVG_BYTES });
    } catch {
      return Buffer.from(BLANK_SVG);
    }
  }
  const text = textOfBytes(bytes);
  if (!isSvg(text)) return null;
  return bytes.length > MAX_SVG_BYTES || svgReachesOut(text) ? Buffer.from(BLANK_SVG) : null;
}

/** Whether a text chunk (a web page, rich text, a web archive) may read something from outside when it is imported. */
export function textChunkReachesOut(data: Buffer): boolean {
  const text = textOfBytes(data);
  // Rich text with any field, and a web archive, are not read apart: they are left out. Words in the text are only words.
  if (/^\s*\{\\rtf/.test(text)) return /(?<!\\)\\(?:fldinst|template|objautlink|objlink)(?![a-z])|pibName/i.test(text);
  if (/Content-Location:/i.test(text)) return true;
  // Only markup and style sheets read anything.
  // A `>` inside a quoted value does not end a tag.
  const markup = (text.match(/<style\b[\s\S]*?(?:<\/style\s*>|$)|<[A-Za-z!/?](?:"[^"]*(?:"|$)|'[^']*(?:'|$)|[^>"'])*>?/gi) ?? []).join('\n');
  if (/file:|@import|url\s*\(|<link\b|<base\b|\bsrcset\s*=|<\?xml-stylesheet/i.test(markup)) return true;
  // A picture is read from the address itself only when it is a raster picture written into it.
  return [...text.matchAll(/\b(?:src|data|background)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+))/gi)].some((match) => !inside((match[1] ?? match[2] ?? match[3] ?? '').trim()));
}
