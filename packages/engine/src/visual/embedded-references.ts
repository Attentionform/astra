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
/** The first bytes of the raster pictures that may be written into an address: PNG, JPEG, GIF, BMP, WebP. A renderer goes by these, not by the declared type. */
const RASTER = /^(?:\x89PNG|\xff\xd8\xff|GIF8|BM|RIFF[\s\S]{4}WEBP)/;

function inside(address: string): boolean {
  if (address === '' || address.startsWith('#')) return true;
  const data = /^data:image\/(?:png|jpe?g|gif|bmp|webp);base64,/i.exec(address);
  return data !== null && RASTER.test(Buffer.from(address.slice(data[0].length, data[0].length + 64), 'base64').toString('latin1'));
}

function textOfBytes(data: Buffer): string {
  if (data[0] === 0xff && data[1] === 0xfe) return data.subarray(2).toString('utf16le');
  if (data[0] === 0xfe && data[1] === 0xff) return Buffer.from(data.subarray(2, data.length - (data.length % 2))).swap16().toString('utf16le');
  return data.toString('utf8').replace(/^\uFEFF/, '');
}

/** Whether a style sheet, or a style attribute, reads anything from outside the picture. A CSS escape can spell any of it, so it counts. */
const styleReachesOut = (css: string): boolean =>
  css.includes('\\') || /@import/i.test(css) || [...css.matchAll(/url\s*\(\s*(['"]?)([^'")]*)\1/gi)].some((match) => !inside(match[2]!.trim()));

/** Whether an SVG names anything outside itself. One that cannot be read as XML counts, for a renderer may still read it. */
function svgReachesOut(text: string): boolean {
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
        if (!inside(attribute.value.trim())) return true;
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
  if (!/<(?:[\w.-]+:)?svg[\s>/]/.test(text)) return null;
  return bytes.length > MAX_SVG_BYTES || svgReachesOut(text) ? Buffer.from(BLANK_SVG) : null;
}

/** Whether a text chunk (a web page, rich text, a web archive) may read something from outside when it is imported. */
export const textChunkReachesOut = (data: Buffer): boolean =>
  /file:|@import|url\s*\(|<link\b|INCLUDE(?:PICTURE|TEXT)|\\\*\\template|Content-Location:|\b(?:src|data|background)\s*=\s*(?!["']?(?:data:|#))/i.test(textOfBytes(data));
