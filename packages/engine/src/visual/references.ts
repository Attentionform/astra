/**
 * Network references in a .docx, and how a render treats them.
 *
 * A .docx can point outside itself: a picture linked from a URL, an attached template on a file share, a
 * linked OLE object, a field that includes text from another file. Word and LibreOffice may fetch such a
 * target when they open the file. A `\\host\share\x` target makes Windows send the user's login hash to
 * `host`, and a dead `http://` host stalls the render.
 *
 * By default a render works on a temporary copy in which these references are retargeted to an inert local
 * name (`neutraliseReferences`); the user's file is never changed. With `allowNetworkReferences` the network
 * references of the copy are left as they are and reported.
 *
 * References to files of this computer (a `file:` address, a path, a relative path that leaves the package)
 * are always neutralised, whatever was allowed: a document must not choose what a render reads from disk.
 * That holds for relationships, for the file of an include field, and inside what the package carries: an SVG
 * picture (however it is named or compressed), and a document or page imported as a chunk.
 *
 * What is covered, exactly (nothing else is inspected, so no claim of "no network traffic" is made):
 *   - every relationship (in every `.rels` part) other than a hyperlink whose target is not a plain local
 *     path: retargeted in place, so relationship ids stay valid;
 *   - the instruction of fields that load external content (INCLUDEPICTURE, INCLUDETEXT, LINK, IMPORT) when
 *     the file argument is not a plain local path, including instructions split across several runs and
 *     `w:fldSimple`; DDE and DDEAUTO fields are always neutralised (they can start programs);
 *   - a field of those types whose instruction holds another field (a nested QUOTE, REF or similar can supply the
 *     address): the whole instruction is replaced, the nested field is judged on its own, and an instruction whose
 *     field type is itself built by a nested field is refused with E_SECURITY.
 * Every part is looked at by content, not by name or extension (a renderer reads a part according to its
 * declared content type, so a main document part could be hidden under any name), except parts over 16 MB that
 * have a media-looking name and that the package declares as something other than XML, which are skipped. A part
 * the package declares as XML, or does not declare, is read whatever it is called.
 * Not inspected: VML `o:href` attributes, mail-merge data-source connection strings, DATABASE fields, content
 * inside embedded objects and imported chunks (altChunk), and anything a renderer does that is not driven by
 * the structures above.
 *
 * Diagnostics are minimal on purpose: scheme class, relationship or field type and part name only. A target
 * itself (host, path, query, credentials) is never put into a result, a log or an error.
 */

import { isEncryptedOoxmlPackage } from './cfb';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import AdmZip from '../adm-zip-safe';
import { checkZipBombCeilings } from '../zip-hardening';
import { codedError } from './renderer-preference';
import { assertNoXxe } from '../ooxml/xxe-guard';
import { cleanSvgPart, textChunkReachesOut } from './embedded-references';
import { resolvePartName } from '../ooxml/prune-unused-parts';

export const NETWORK_REFERENCES_ENV = 'ASTRA_ALLOW_NETWORK_REFERENCES';
export const INERT_TARGET = 'astra-reference-not-loaded';
/** Report lists are capped so a document with thousands of links cannot produce a huge payload; counts stay exact. */
export const REFERENCE_LIST_CAP = 50;

/**
 * What kind of reference was found in a document: `network`, `unknown-scheme`, `unparseable`, `dde`, `local` or `embedded-content`.
 */
export type ReferenceClass = 'network' | 'unknown-scheme' | 'unparseable' | 'dde' | 'local' | 'embedded-content';
export type ReferenceScheme = 'http' | 'https' | 'ftp' | 'file' | 'unc' | 'other';

/**
 * One reference that the render check found: the package part, its id, whether it is a relationship or a field, its type, and its class.
 */
export interface ReferenceEntry {
  /** Package part holding the reference (document-internal name, e.g. `word/_rels/document.xml.rels`). */
  part: string;
  /** Relationship id, or `field#N` for the Nth recognised field in the part. */
  id: string;
  kind: 'relationship' | 'field';
  /** Relationship type's last segment (`image`, `attachedTemplate`) or the field type (`INCLUDEPICTURE`). */
  type: string;
  class: ReferenceClass;
  scheme?: ReferenceScheme;
}

/** Parse the option from a flag, parameter or ASTRA_ALLOW_NETWORK_REFERENCES. Empty means "not set". */
export function parseAllowNetworkReferences(
  raw: unknown,
  source: 'flag' | 'parameter' | typeof NETWORK_REFERENCES_ENV = 'parameter'
): boolean | undefined {
  if (raw === undefined || raw === null) return undefined;
  if (typeof raw === 'boolean') return raw;
  if (typeof raw === 'string') {
    const v = raw.trim().toLowerCase();
    if (v === '') return undefined;
    if (['1', 'true', 'yes', 'on'].includes(v)) return true;
    if (['0', 'false', 'no', 'off'].includes(v)) return false;
  }
  throw codedError(
    'E_VALIDATION',
    `E_VALIDATION: ${source} allowNetworkReferences must be true or false (1/0, yes/no, on/off).`,
    `Use ${NETWORK_REFERENCES_ENV}=1 to allow, ${NETWORK_REFERENCES_ENV}=0 (or unset it) to neutralise network references.`
  );
}

/** Explicit per-call value (including an explicit `false`) > ASTRA_ALLOW_NETWORK_REFERENCES > false. */
export function effectiveAllowNetworkReferences(
  explicit: boolean | string | undefined,
  env: NodeJS.ProcessEnv = process.env
): boolean {
  const fromCall = parseAllowNetworkReferences(explicit, 'parameter');
  if (fromCall !== undefined) return fromCall;
  return parseAllowNetworkReferences(env[NETWORK_REFERENCES_ENV], NETWORK_REFERENCES_ENV) ?? false;
}

// ---------------------------------------------------------------------------------------------------------
// Classification of one target (a relationship Target or a field's file argument)
// ---------------------------------------------------------------------------------------------------------

export interface TargetClassification {
  class: 'network' | 'unknown-scheme' | 'unparseable' | 'local';
  scheme?: ReferenceScheme;
}

// eslint-disable-next-line no-control-regex -- the point is to detect control characters in a target
const CONTROL_CHARS = /[\u0000-\u001f\u007f]/;
const MAX_TARGET_LENGTH = 4096;
const KNOWN_NETWORK_SCHEMES: Record<string, ReferenceScheme> = {
  http: 'http',
  https: 'https',
  ftp: 'ftp',
  ftps: 'ftp',
};

function classifyFileUri(t: string): TargetClassification {
  let r = t.slice('file:'.length).replace(/\\/g, '/');
  if (r.startsWith('//')) {
    const after = r.slice(2);
    const slash = after.indexOf('/');
    const authority = slash < 0 ? after : after.slice(0, slash);
    const rest = slash < 0 ? '' : after.slice(slash);
    // `file://host/share` is a network location; `file:///C:/x` (empty authority), `file://localhost/` and a
    // drive written as the authority (`file://C:/x`) are local.
    if (authority !== '' && authority.toLowerCase() !== 'localhost' && !/^[a-z][:|]$/i.test(authority)) {
      return { class: 'network', scheme: 'file' };
    }
    r = rest;
  }
  // `file:////host/share` and `file:///\\host\share` carry a UNC path after the empty authority.
  if (r.startsWith('//')) return { class: 'network', scheme: 'file' };
  return { class: 'local' };
}

function classifyOne(raw: string): TargetClassification {
  const t = raw.trim();
  if (t === '') return { class: 'local' };
  if (t.length > MAX_TARGET_LENGTH || CONTROL_CHARS.test(t)) return { class: 'unparseable' };
  if (/^[\\/]{2}/.test(t)) {
    // `\\?\C:\x` and `\\.\C:\x` are local device paths; `\\?\UNC\host\x` is a network path; any other
    // device namespace is not understood, so it is not trusted.
    if (/^[\\/]{2}[?.][\\/]/.test(t)) {
      const rest = t.slice(4);
      if (/^[a-z]:([\\/]|$)/i.test(rest)) return { class: 'local' };
      if (/^unc[\\/]/i.test(rest)) return { class: 'network', scheme: 'unc' };
      return { class: 'unparseable' };
    }
    return { class: 'network', scheme: 'unc' };
  }
  const m = /^([a-z][a-z0-9+.-]*):/i.exec(t);
  if (m) {
    const scheme = m[1].toLowerCase();
    if (scheme.length === 1) return { class: 'local' }; // a drive letter
    if (scheme === 'file') return classifyFileUri(t);
    const known = KNOWN_NETWORK_SCHEMES[scheme];
    if (known) return { class: 'network', scheme: known };
    return { class: 'unknown-scheme', scheme: 'other' };
  }
  // A scheme separator that the pattern above did not recognise (odd leading characters) is not trusted.
  if (/:[\\/]{2}/.test(t)) return { class: 'unparseable' };
  return { class: 'local' };
}

const SEVERITY: Record<TargetClassification['class'], number> = { network: 3, 'unknown-scheme': 2, unparseable: 1, local: 0 };

/**
 * Classify a target. The raw text and up to three rounds of percent-decoding are all checked and the most
 * severe result wins, so `%5C%5Chost%5Cshare` cannot hide a UNC path.
 */
export function classifyTarget(raw: string): TargetClassification {
  const variants: string[] = [raw];
  let cur = raw;
  for (let i = 0; i < 3; i++) {
    let next: string;
    try {
      next = decodeURIComponent(cur);
    } catch {
      // Malformed escapes: keep the text we have and also look at a lenient decode.
      next = cur.replace(/%([0-9a-f]{2})/gi, (_m, h: string) => String.fromCharCode(parseInt(h, 16)));
    }
    if (next === cur) break;
    variants.push(next);
    cur = next;
  }
  let best: TargetClassification = { class: 'local' };
  for (const v of variants) {
    const c = classifyOne(v);
    if (SEVERITY[c.class] > SEVERITY[best.class]) best = c;
  }
  return best;
}

// ---------------------------------------------------------------------------------------------------------
// Field instruction parsing
// ---------------------------------------------------------------------------------------------------------

interface FieldToken {
  raw: string;
  /** Text with quotes removed and `\\` / `\"` unescaped. */
  value: string;
  quoted: boolean;
  start: number;
  end: number;
}

const DDE_FIELDS = new Set(['DDE', 'DDEAUTO']);
/** Field types whose arguments name an external file (every non-switch argument is judged, see below). */
const FILE_FIELDS = new Set(['INCLUDEPICTURE', 'INCLUDETEXT', 'IMPORT', 'LINK']);
const MAX_INSTRUCTION_LENGTH = 32768;

/** Split an instruction (after the field type) into quoted and unquoted tokens, keeping their source spans. */
function tokenizeInstruction(text: string, from: number): FieldToken[] {
  const tokens: FieldToken[] = [];
  let i = from;
  while (i < text.length) {
    if (/\s/.test(text[i])) {
      i++;
      continue;
    }
    const start = i;
    if (text[i] === '"') {
      i++;
      let value = '';
      while (i < text.length && text[i] !== '"') {
        if (text[i] === '\\' && i + 1 < text.length && (text[i + 1] === '\\' || text[i + 1] === '"')) {
          value += text[i + 1];
          i += 2;
        } else {
          value += text[i];
          i++;
        }
      }
      if (i < text.length) i++; // closing quote (an unterminated quote runs to the end)
      tokens.push({ raw: text.slice(start, i), value, quoted: true, start, end: i });
    } else {
      while (i < text.length && !/\s/.test(text[i])) i++;
      const raw = text.slice(start, i);
      tokens.push({ raw, value: raw, quoted: false, start, end: i });
    }
  }
  return tokens;
}

function isSwitch(t: FieldToken): boolean {
  return !t.quoted && /^\\[^\\]/.test(t.raw);
}

interface FieldVerdict {
  type: string;
  /** New instruction text when the field must be neutralised. */
  rewritten?: string;
  /** New instruction text that takes out only the files of this computer, for when network addresses may stay. */
  localRewritten?: string;
  class: ReferenceClass;
  scheme?: ReferenceScheme;
}

/** An argument of an include field that can be a file: a path, an address, or a name with an extension. A converter or bookmark name is not. */
const PATH_LIKE = /[\\/]|^file:|^[a-z]:|\.[A-Za-z0-9]{1,5}$/i;

/** Decide what a field instruction needs. Returns null when it is not a field type of interest. */
export function inspectFieldInstruction(instruction: string): FieldVerdict | null {
  const m = /^\s*([A-Za-z]+)/.exec(instruction);
  if (!m) return null;
  const type = m[1].toUpperCase();
  const isDde = DDE_FIELDS.has(type);
  if (!isDde && !FILE_FIELDS.has(type)) return null;
  if (isDde) return { type, rewritten: ' QUOTE "" ', class: 'dde' };
  if (instruction.length > MAX_INSTRUCTION_LENGTH) return { type, rewritten: ' QUOTE "" ', class: 'unparseable' };
  // Every argument that is not a switch is judged, not only the one at the file position: a switch can take an
  // argument of its own (`INCLUDETEXT \c "HTML" "http://host/f"`), which shifts the position of the file name.
  // An argument that is a converter name or a bookmark is local and stays; anything else is retargeted.
  const tokens = tokenizeInstruction(instruction, m[0].length);
  const args = tokens.filter((t) => !isSwitch(t));
  if (args.length === 0) return { type, class: 'local' };
  let best: TargetClassification = { class: 'local' };
  const retarget: FieldToken[] = [];
  const local: FieldToken[] = [];
  // The argument that names the file, whatever it looks like: the first, and the second of LINK, whose first names a program.
  // What follows \c, \n, \t or \x belongs to that switch.
  const named = args.filter((arg) => !/^\\[cntx]$/i.test(tokens[tokens.indexOf(arg) - 1]?.raw ?? ''))[type === 'LINK' ? 1 : 0];
  for (const arg of args) {
    // An unquoted token is classified both as written and with doubled backslashes collapsed.
    const classes = [classifyTarget(arg.value)];
    if (!arg.quoted) classes.push(classifyTarget(arg.raw.replace(/\\\\/g, '\\')));
    let worst = classes[0];
    for (const c of classes) if (SEVERITY[c.class] > SEVERITY[worst.class]) worst = c;
    if (worst.class === 'local') {
      if (arg === named || (!(type === 'LINK' && arg === args[0]) && PATH_LIKE.test(arg.value))) local.push(arg);
      continue;
    }
    retarget.push(arg);
    if (SEVERITY[worst.class] > SEVERITY[best.class]) best = worst;
  }
  const without = (tokens: readonly FieldToken[]) =>
    [...tokens].sort((x, y) => y.start - x.start).reduce((text, arg) => `${text.slice(0, arg.start)}"${INERT_TARGET}"${text.slice(arg.end)}`, instruction);
  if (retarget.length === 0 && local.length === 0) return { type, class: 'local' };
  return {
    type,
    rewritten: without([...retarget, ...local]),
    class: best.class,
    ...(best.scheme ? { scheme: best.scheme } : {}),
    ...(local.length > 0 ? { localRewritten: without(local) } : {}),
  };
}

// ---------------------------------------------------------------------------------------------------------
// Package scan / rewrite
// ---------------------------------------------------------------------------------------------------------

const W_NAMESPACES = new Set([
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  'http://purl.oclc.org/ooxml/wordprocessingml/main',
]);
const XML_NS = 'http://www.w3.org/XML/1998/namespace';
/** Parts bigger than this that carry a media-like name are not read (inflating them to look inside is not worth it). */
const SNIFF_LIMIT_BYTES = 16 * 1024 * 1024;
const MEDIA_NAME = /\.(?:png|jpe?g|gif|bmp|tiff?|emf|wmf|wdp|svg|ico|mp3|mp4|m4a|wav|avi|mov|mpe?g|wmv|webm|ogg|ttf|otf|odttf|fntdata|bin|pdf|zip|docx|xlsx|pptx)$/i;
const MAX_PART_BYTES = 128 * 1024 * 1024;

/**
 * What the package says each part is. A part is identified by its content type (an Override for its name, else the
 * Default for its extension), not by its name: a settings or main document part can carry any name, `.bin` included.
 * A package whose content types cannot be read gives `undefined` for every part, and such parts are inspected.
 */
function contentTypeResolver(zip: InstanceType<typeof AdmZip>): (partName: string) => string | undefined {
  const overrides = new Map<string, string>();
  const defaults = new Map<string, string>();
  try {
    const entry = zip.getEntry('[Content_Types].xml');
    if (entry && entry.header.size <= SNIFF_LIMIT_BYTES) {
      const { text } = decodePart('[Content_Types].xml', entry.getData());
      const doc = parseXml('[Content_Types].xml', text) as unknown as { getElementsByTagNameNS(ns: string, ln: string): ArrayLike<Element> };
      const defs = doc.getElementsByTagNameNS('*', 'Default');
      for (let i = 0; i < defs.length; i++) defaults.set((defs[i].getAttribute('Extension') ?? '').toLowerCase(), defs[i].getAttribute('ContentType') ?? '');
      const ovs = doc.getElementsByTagNameNS('*', 'Override');
      for (let i = 0; i < ovs.length; i++) overrides.set((ovs[i].getAttribute('PartName') ?? '').replace(/^\//, '').toLowerCase(), ovs[i].getAttribute('ContentType') ?? '');
    }
  } catch {
    overrides.clear();
    defaults.clear();
  }
  return (partName: string): string | undefined => {
    const lower = partName.replace(/\\/g, '/').toLowerCase();
    const o = overrides.get(lower);
    if (o !== undefined) return o;
    const ext = lower.includes('.') ? lower.slice(lower.lastIndexOf('.') + 1) : '';
    return defaults.get(ext);
  };
}

/** True for a declared XML content type (`application/xml`, `text/xml`, `application/...+xml`); `image/svg+xml` is media, not XML. */
function isXmlContentType(contentType: string | undefined): boolean {
  return contentType !== undefined && /^(?:application|text)\/(?:[\w.+-]+\+)?xml\s*(?:;|$)/i.test(contentType.trim());
}

/** A part over the part ceiling that is XML by name or by the package's own declaration: it cannot be inspected. */
function isOversizedXml(lowerName: string, size: number, contentType: string | undefined): boolean {
  return size > MAX_PART_BYTES && (lowerName.endsWith('.xml') || isXmlContentType(contentType));
}

/**
 * Large parts that look like media by name are not read (a 100 MB video is not an XML part). A part that the package
 * declares as XML, or does not declare at all, is read whatever it is called.
 */
function isLargeMedia(lowerName: string, size: number, contentType: string | undefined): boolean {
  return size > SNIFF_LIMIT_BYTES && MEDIA_NAME.test(lowerName) && contentType !== undefined && !isXmlContentType(contentType);
}

export interface ReferenceAnalysis {
  /** The bytes to render: the input itself when nothing had to change. */
  docx: Buffer;
  changed: boolean;
  /** References that were (or, in scan-only mode, would be) neutralised. */
  found: ReferenceEntry[];
  /** Local-path references that were kept. */
  local: ReferenceEntry[];
  /** Embedded or imported content that is not inspected. */
  notInspected: ReferenceEntry[];
}

function failClosed(message: string): Error {
  return codedError(
    'E_SECURITY',
    `E_SECURITY: references in the document could not be checked: ${message}`,
    'Repair the document (open and save it in Word), then render it again. What cannot be checked could name files of this computer.'
  );
}

function getAttr(el: Element, local: string): string | null {
  const direct = el.getAttribute(local);
  if (direct !== null && direct !== '') return direct;
  const attrs = el.attributes;
  for (let i = 0; i < attrs.length; i++) {
    const a = attrs.item(i);
    if (a && (a.localName === local || a.name.endsWith(`:${local}`))) return a.value;
  }
  return null;
}

function relTypeTail(type: string): string {
  const tail = type.replace(/[#?].*$/, '').split('/').pop() ?? type;
  return tail.slice(0, 48) || 'unknown';
}

function parseXml(name: string, xml: string): Document {
  try { assertNoXxe(xml, `part "${name}"`); } catch { throw failClosed(`part "${name}" carries a DOCTYPE or entity declaration`); }
  const problems: string[] = [];
  const doc = new DOMParser({
    errorHandler: {
      warning: (m: string) => problems.push(String(m)),
      error: (m: string) => problems.push(String(m)),
      fatalError: (m: string) => problems.push(String(m)),
    },
  }).parseFromString(xml, 'text/xml');
  if (problems.length > 0 || !doc || !doc.documentElement) throw failClosed(`part "${name}" is not well-formed XML`);
  return doc as unknown as Document;
}

/** How a part's bytes map to text, kept so a rewritten part goes back out in the encoding it came in. */
interface PartEncoding {
  utf16?: 'le' | 'be';
  /** The bytes started with a byte order mark (UTF-8 BOM or UTF-16 BOM). */
  bom: boolean;
}

const isXmlSpace = (c: number): boolean => c === 0x20 || c === 0x09 || c === 0x0a || c === 0x0d;

/**
 * UTF-16 XML: an optional BOM (FF FE or FE FF), then any XML white space, then `<`. White space may come
 * before the root element, so `<` is not always the first character. A binary part that merely starts with a
 * BOM or with a NUL-separated byte is not text and does not match.
 */
function utf16Endianness(data: Buffer): 'le' | 'be' | undefined {
  if (data.length < 4) return undefined;
  const bom: 'le' | 'be' | undefined = data[0] === 0xff && data[1] === 0xfe ? 'le' : data[0] === 0xfe && data[1] === 0xff ? 'be' : undefined;
  const orders: Array<'le' | 'be'> = bom ? [bom] : ['le', 'be'];
  for (const order of orders) {
    let i = bom ? 2 : 0;
    // Code unit i is data[i] (low byte) and data[i + 1] (high byte) in LE, the other way round in BE.
    const lo = (k: number): number => (order === 'le' ? data[k] : data[k + 1]);
    const hi = (k: number): number => (order === 'le' ? data[k + 1] : data[k]);
    while (i + 1 < data.length && hi(i) === 0 && isXmlSpace(lo(i))) i += 2;
    if (i + 1 < data.length && hi(i) === 0 && lo(i) === 0x3c) return order;
  }
  return undefined;
}

/** UTF-32 text (an encoding an OPC package does not allow) that these checks cannot read. */
function looksLikeUtf32(data: Buffer): boolean {
  if (data.length < 4) return false;
  const [a, b, c, d] = [data[0], data[1], data[2], data[3]];
  return (
    (a === 0xff && b === 0xfe && c === 0 && d === 0) ||
    (a === 0 && b === 0 && c === 0xfe && d === 0xff) ||
    (a === 0x3c && b === 0 && c === 0 && d === 0) ||
    (a === 0 && b === 0 && c === 0 && d === 0x3c)
  );
}

/** Does the part start like an XML document (after a UTF-8 BOM and any white space)? */
function looksLikeXml(data: Buffer): boolean {
  let i = 0;
  if (data[0] === 0xef && data[1] === 0xbb && data[2] === 0xbf) i = 3;
  while (i < data.length && isXmlSpace(data[i])) i++;
  return data[i] === 0x3c;
}

/** White space before the first tag is legal before a root element; a parser would reject it before an XML declaration. */
function stripLeadingSpace(text: string): string {
  return text.replace(/^[ \t\r\n]+/, '');
}

function decodePart(name: string, data: Buffer): { text: string; enc: PartEncoding } {
  if (data.length > MAX_PART_BYTES) throw failClosed(`part "${name}" is larger than ${MAX_PART_BYTES >> 20} MB`);
  const utf16 = utf16Endianness(data);
  if (utf16) {
    if (data.length % 2 !== 0) throw failClosed(`part "${name}" is not valid UTF-16`);
    let bytes = data;
    if (utf16 === 'be') {
      bytes = Buffer.from(data); // swap on a copy, the zip entry stays as it was
      bytes.swap16();
    }
    let text = bytes.toString('utf16le');
    const bom = text.charCodeAt(0) === 0xfeff;
    if (bom) text = text.slice(1);
    return { text: stripLeadingSpace(text), enc: { utf16, bom } };
  }
  let text = data.toString('utf8');
  const bom = text.charCodeAt(0) === 0xfeff;
  if (bom) text = text.slice(1);
  return { text: stripLeadingSpace(text), enc: { bom } };
}

function encodePart(xml: string, enc: PartEncoding): Buffer {
  if (!enc.utf16) return Buffer.from(xml, 'utf8');
  const bytes = Buffer.from((enc.bom ? '\ufeff' : '') + xml, 'utf16le');
  if (enc.utf16 === 'be') bytes.swap16();
  return bytes;
}

function serialise(doc: Document): string {
  return new XMLSerializer().serializeToString(doc as never);
}

function processRels(name: string, data: Buffer, mode: Mode, out: ReferenceAnalysis, chunks: Set<string>): Buffer | null {
  const { text, enc } = decodePart(name, data);
  const doc = parseXml(name, text);
  const rels = (doc as unknown as { getElementsByTagNameNS(ns: string, ln: string): ArrayLike<Element> }).getElementsByTagNameNS('*', 'Relationship');
  let changed = false;
  for (let i = 0; i < rels.length; i++) {
    const rel = rels[i];
    const type = rel.getAttribute('Type') ?? '';
    const target = rel.getAttribute('Target') ?? '';
    const id = (rel.getAttribute('Id') ?? `#${i}`).slice(0, 64);
    const tail = relTypeTail(type);
    if (/\/hyperlink$/i.test(type.replace(/[#?].*$/, ''))) continue; // followed on click, not on open
    const external = /^external$/i.test(rel.getAttribute('TargetMode') ?? '');
    const cls = classifyTarget(target);
    if (cls.class === 'local') {
      // Without a mode a target is a part of the package, unless it is written as a file address.
      // So is one that leads out of the package.
      if (external || /^\s*file(?::|%3a)/i.test(target) || resolvePartName(target, name.replace(/(^|\/)_rels\//, '$1').replace(/\.rels$/i, '')) === null) {
        out.local.push({ part: name, id, kind: 'relationship', type: tail, class: 'local' });
      } else {
        if (/aFChunk$/i.test(tail)) {
          const part = resolvePartName(target, name.replace(/(^|\/)_rels\//, '$1').replace(/\.rels$/i, ''));
          if (part !== null) chunks.add(part.toLowerCase());
        } else if (/(?:oleObject|package)$/i.test(tail)) {
          out.notInspected.push({ part: name, id, kind: 'relationship', type: tail, class: 'embedded-content' });
        }
        continue;
      }
    } else {
      out.found.push({ part: name, id, kind: 'relationship', type: tail, class: cls.class, ...(cls.scheme ? { scheme: cls.scheme } : {}) });
      if (mode.keepNetwork) continue;
    }
    if (mode.mutate) {
      rel.setAttribute('Target', INERT_TARGET);
      rel.setAttribute('TargetMode', 'External');
      changed = true;
    }
  }
  return changed ? encodePart(serialise(doc), enc) : null;
}

interface Mode {
  mutate: boolean;
  keepNetwork: boolean;
}

interface FieldFrame {
  nodes: Element[];
  separated: boolean;
  /**
   * Another field begins inside this field's instruction (before the separator). Its result becomes part of this
   * instruction, so this frame's own text is not the whole instruction.
   */
  nested: boolean;
  /** The frame's own instruction text before the first nested field began. */
  prefix: string;
}

function textOf(el: Element): string {
  return el.textContent ?? '';
}

function setInstructionText(first: Element, rest: Element[], text: string): void {
  while (first.firstChild) first.removeChild(first.firstChild);
  first.appendChild(first.ownerDocument.createTextNode(text));
  first.setAttributeNS(XML_NS, 'xml:space', 'preserve');
  for (const el of rest) {
    while (el.firstChild) el.removeChild(el.firstChild);
  }
}

function setFldSimpleInstruction(el: Element, text: string): void {
  const attrs = el.attributes;
  for (let i = 0; i < attrs.length; i++) {
    const a = attrs.item(i);
    if (a && (a.localName === 'instr' || a.name.endsWith(':instr'))) {
      a.value = text;
      a.nodeValue = text;
      return;
    }
  }
}

function processFieldsPart(name: string, data: Buffer, mode: Mode, out: ReferenceAnalysis, declaredXml: boolean): Buffer | null {
  const isXml = declaredXml || /\.xml$/i.test(name);
  const utf16 = utf16Endianness(data) !== undefined;
  if (!utf16 && !looksLikeXml(data)) {
    // An .xml part in an encoding these checks cannot read could hide a field: fail closed rather than skip it.
    if (isXml && looksLikeUtf32(data)) throw failClosed(`part "${name}" is not UTF-8 or UTF-16 encoded`);
    return null;
  }
  // A binary part that happens to look like UTF-16 text but has an odd length is not XML; an .xml part is.
  if (utf16 && data.length % 2 !== 0 && !isXml) return null;
  // Cheap pre-filter on the raw bytes: most parts hold no field at all. `InstrText` also matches `delInstrText`.
  // A UTF-16 part is decoded first (it is rare), because its bytes never match a UTF-8 search string.
  let decoded: { text: string; enc: PartEncoding } | undefined;
  if (utf16) {
    decoded = decodePart(name, data);
    if (!decoded.text.includes('nstrText') && !decoded.text.includes('fldSimple')) return null;
  } else if (!data.includes('nstrText') && !data.includes('fldSimple')) {
    return null;
  }
  const { text, enc } = decoded ?? decodePart(name, data);
  const doc = parseXml(name, text);
  let ordinal = 0;
  let changed = false;

  const record = (v: FieldVerdict): void => {
    ordinal++;
    const entry: ReferenceEntry = { part: name, id: `field#${ordinal}`, kind: 'field', type: v.type, class: v.class, ...(v.scheme ? { scheme: v.scheme } : {}) };
    if (v.class === 'local') out.local.push(entry);
    else out.found.push(entry);
  };
  /** A network address stays when the caller allowed it; a file of this computer never does. */
  const replacement = (v: FieldVerdict): string | undefined => {
    if (!mode.mutate) return undefined;
    return mode.keepNetwork && v.class !== 'local' && v.class !== 'dde' ? v.localRewritten : v.rewritten;
  };

  const finalizeComplex = (nodes: Element[], frame?: FieldFrame): void => {
    if (frame?.nested) {
      // A nested field can supply any part of this instruction, so the frame's own text proves nothing: a QUOTE field
      // can hand INCLUDETEXT a network address that neither frame shows as one. The field type must stand complete in
      // this frame's own text before the nested field ("INCLUDETEXT" then white space, or a formula "="); if it
      // does not, the instruction cannot be judged and the document is refused. Otherwise an external-content field
      // is rewritten as a whole: its nested field stays, and is judged on its own, but becomes an argument of QUOTE.
      const own = /^\s*(?:([A-Za-z]+)\s|=)/.exec(frame.prefix);
      if (!own) throw failClosed('a field instruction that is partly built by another field cannot be checked');
      const type = (own[1] ?? '').toUpperCase();
      if (DDE_FIELDS.has(type) || FILE_FIELDS.has(type)) {
        const own2 = inspectFieldInstruction(frame.prefix + ' ');
        const keep = own2 !== null && own2.class !== 'local' ? own2 : undefined;
        const verdict: FieldVerdict = { type, rewritten: ' QUOTE "" ', class: DDE_FIELDS.has(type) ? 'dde' : keep ? keep.class : 'unparseable', ...(keep?.scheme ? { scheme: keep.scheme } : {}) };
        record(verdict);
        // A field built by another field cannot be judged part by part: it goes whole, whatever was allowed.
        if (mode.mutate && nodes.length > 0) {
          setInstructionText(nodes[0], nodes.slice(1), ' QUOTE "" ');
          changed = true;
        }
      }
      return;
    }
    if (nodes.length === 0) return;
    const instruction = nodes.map(textOf).join('');
    const v = inspectFieldInstruction(instruction);
    if (!v) return;
    record(v);
    const next = replacement(v);
    if (next !== undefined) {
      setInstructionText(nodes[0], nodes.slice(1), next);
      changed = true;
    }
  };

  const stack: FieldFrame[] = [];
  /** A field starts here: if it is inside the instruction part of an open complex field, that field is nested-into. */
  const markNested = (): void => {
    const parent = stack.length > 0 ? stack[stack.length - 1] : undefined;
    if (parent && !parent.separated) {
      if (!parent.nested) parent.prefix = parent.nodes.map(textOf).join('');
      parent.nested = true;
    }
  };
  const todo: Node[] = [doc.documentElement];
  while (todo.length > 0) {
    const node = todo.pop() as Node;
    if (node.nodeType === 1) {
      const el = node as Element;
      if (el.namespaceURI !== null && W_NAMESPACES.has(el.namespaceURI)) {
        const ln = el.localName;
        if (ln === 'fldChar') {
          const kind = getAttr(el, 'fldCharType');
          if (kind === 'begin') {
            markNested();
            stack.push({ nodes: [], separated: false, nested: false, prefix: '' });
          }
          else if (kind === 'separate') {
            if (stack.length > 0) stack[stack.length - 1].separated = true;
          } else if (kind === 'end') {
            const frame = stack.pop();
            if (frame) finalizeComplex(frame.nodes, frame);
          }
        } else if (ln === 'instrText' || ln === 'delInstrText') {
          const top = stack.length > 0 ? stack[stack.length - 1] : undefined;
          if (top && !top.separated) top.nodes.push(el);
          else finalizeComplex([el]); // an instruction outside a begin..separate span: judged on its own
        } else if (ln === 'fldSimple') {
          markNested(); // a simple field inside a complex field's instruction supplies part of it just the same
          const instr = getAttr(el, 'instr');
          if (instr !== null) {
            const v = inspectFieldInstruction(instr);
            if (v) {
              record(v);
              const next = replacement(v);
              if (next !== undefined) {
                setFldSimpleInstruction(el, next);
                changed = true;
              }
            }
          }
        }
      }
      for (let c = el.lastChild; c; c = c.previousSibling) todo.push(c);
    }
  }
  // A field that was begun and never ended is still judged (fail closed).
  while (stack.length > 0) {
    const frame = stack.pop() as FieldFrame;
    finalizeComplex(frame.nodes, frame);
  }
  return changed ? encodePart(serialise(doc), enc) : null;
}

/**
 * Find (and, with `mutate`, retarget) network references. Returns the original buffer object when nothing
 * had to change. Throws E_SECURITY when the package cannot be checked (fail closed).
 */
export function analyseReferences(docx: Buffer, opts: { mutate: boolean; keepNetwork?: boolean }, depth = 0): ReferenceAnalysis {
  const out: ReferenceAnalysis = { docx, changed: false, found: [], local: [], notInspected: [] };
  let zip: InstanceType<typeof AdmZip>;
  try {
    zip = new AdmZip(docx);
    // Only the total size bounds the work here. The per-entry ratio is a policy for opening a file; a document the
    // engine itself wrote (a blank bitmap compresses 1000:1) must still be exportable.
    checkZipBombCeilings(zip as never, { sourceCompressedBytes: docx.length, maxRatio: Number.MAX_SAFE_INTEGER });
  } catch (err: unknown) {
    if ((err as { code?: string })?.code === 'E_LIMIT' || /\[E_LIMIT\]/.test(String((err as Error)?.message))) throw err;
    // A password-protected document is not a zip package, and its content cannot be read without the password,
    // so no renderer can follow a reference in it. The renderer reports the password itself.
    if (isEncryptedOoxmlPackage(docx)) return out;
    throw failClosed('the file is not a readable zip package');
  }
  const entries = zip.getEntries();
  const contentTypeOf = contentTypeResolver(zip);
  const seen = new Set<string>();
  for (const e of entries) {
    const key = e.entryName.replace(/\\/g, '/').toLowerCase();
    if (seen.has(key)) throw failClosed('the package contains two parts with the same name');
    seen.add(key);
  }
  const updates = new Map<string, Buffer>();
  const mode: Mode = { mutate: opts.mutate, keepNetwork: opts.keepNetwork === true };
  const chunks = new Set<string>();
  for (const e of entries) {
    if (e.isDirectory) continue;
    const name = e.entryName.replace(/\\/g, '/');
    const lower = name.toLowerCase();
    const declared = contentTypeOf(name);
    const size = e.header.size;
    const isRelsType = declared !== undefined && /relationships\+xml/i.test(declared);
    const isRelsName = lower.endsWith('.rels');
    // A relationships part is known by its content type as well as by its name. A part named `.rels` that the package
    // declares as some other XML type is read both ways, because Word decides by the type and other readers by the name.
    const alsoFields = isRelsName && declared !== undefined && !isRelsType;
    if (isRelsName || isRelsType) {
      if (alsoFields && size > MAX_PART_BYTES) throw failClosed(`part "${name}" is larger than ${MAX_PART_BYTES >> 20} MB`);
      const data = e.getData();
      const next = processRels(name, data, mode, out, chunks);
      let bytes: Buffer | null = next;
      if (alsoFields) {
        const more = processFieldsPart(name, next ?? data, mode, out, isXmlContentType(declared));
        if (more !== null) bytes = more;
      }
      if (bytes !== null) updates.set(e.entryName, bytes);
    } else {
      if (isOversizedXml(lower, size, declared)) throw failClosed(`part "${name}" is larger than ${MAX_PART_BYTES >> 20} MB`);
      if (size > MAX_PART_BYTES) continue;
      // A picture can be an SVG whatever its name and declared type say: it is told by its first element.
      {
        const picture = cleanSvgPart(e.getData());
        if (picture !== null) {
          out.local.push({ part: name, id: 'svg', kind: 'relationship', type: 'image', class: 'local' });
          if (opts.mutate) updates.set(e.entryName, picture);
          continue;
        }
      }
      if (isLargeMedia(lower, size, declared)) continue;
      const next = processFieldsPart(name, e.getData(), mode, out, isXmlContentType(declared));
      if (next !== null) updates.set(e.entryName, next);
    }
  }
  // A chunk is imported into the document when it is opened, with what it names.
  for (const e of entries) {
    if (e.isDirectory || !chunks.has(e.entryName.replace(/\\/g, '/').toLowerCase())) continue;
    const data = updates.get(e.entryName) ?? e.getData();
    const chunk: ReferenceEntry = { part: e.entryName, id: 'chunk', kind: 'relationship', type: 'aFChunk', class: 'local' };
    if (data[0] === 0x50 && data[1] === 0x4b) {
      if (depth >= 2) throw failClosed('documents are imported into one another too deeply');
      const inner = analyseReferences(data, opts, depth + 1);
      out.found.push(...inner.found);
      out.local.push(...inner.local);
      if (inner.changed) updates.set(e.entryName, inner.docx);
    } else if (textChunkReachesOut(data)) {
      out.local.push(chunk);
      if (opts.mutate) updates.set(e.entryName, Buffer.from(' '));
    } else out.notInspected.push({ ...chunk, class: 'embedded-content' });
  }
  if (opts.mutate && updates.size > 0) {
    for (const [entryName, bytes] of updates) zip.updateFile(entryName, bytes);
    out.docx = zip.toBuffer();
    out.changed = true;
  }
  return out;
}

/**
 * Word asks "update the fields in this document?" when the settings part holds `w:updateFields`. For a hidden Word
 * that is a visible dialog nobody can answer: the render waits until its timeout and a hidden Word stays behind.
 * The render copy never asks: the setting is removed from it (the user's file is not changed). Returns the same
 * buffer when there is nothing to remove, or when a part cannot be read as XML (it is then left as it is). A part
 * too large to inspect (an XML part over the part ceiling) refuses the render with E_SECURITY, as the scan does.
 */
export function removeUpdateFields(docx: Buffer): Buffer {
  let zip: InstanceType<typeof AdmZip>;
  try {
    zip = new AdmZip(docx);
  } catch {
    return docx;
  }
  const updates = new Map<string, Buffer>();
  const contentTypeOf = contentTypeResolver(zip);
  for (const e of zip.getEntries()) {
    if (e.isDirectory) continue;
    const name = e.entryName.replace(/\\/g, '/');
    const lower = name.toLowerCase();
    const declared = contentTypeOf(name);
    // The same limits as the reference scan: only a part over 16 MiB with a media-looking name that the package does not
    // declare as XML is skipped, and an XML part over the part ceiling cannot be inspected, so the render is refused
    // instead of going ahead with a settings part that may still hold the setting.
    if (isOversizedXml(lower, e.header.size, declared)) throw failClosed(`part "${e.entryName}" is larger than ${MAX_PART_BYTES >> 20} MB`);
    if (e.header.size > MAX_PART_BYTES) continue;
    if (isLargeMedia(lower, e.header.size, declared)) continue;
    try {
      const data = e.getData();
      if (utf16Endianness(data) === undefined && !data.includes('updateFields')) continue;
      const { text, enc } = decodePart(e.entryName, data);
      if (!text.includes('updateFields')) continue;
      const doc = parseXml(e.entryName, text);
      const found = (doc as unknown as { getElementsByTagNameNS(ns: string, ln: string): ArrayLike<Element> }).getElementsByTagNameNS('*', 'updateFields');
      const hits: Element[] = [];
      for (let i = 0; i < found.length; i++) if (found[i].namespaceURI !== null && W_NAMESPACES.has(found[i].namespaceURI as string)) hits.push(found[i]);
      if (hits.length === 0) continue;
      for (const el of hits) el.parentNode?.removeChild(el);
      updates.set(e.entryName, encodePart(serialise(doc), enc));
    } catch {
      /* not readable as XML here: the part is left as it is */
    }
  }
  if (updates.size === 0) return docx;
  for (const [entryName, bytes] of updates) zip.updateFile(entryName, bytes);
  return zip.toBuffer();
}

/** Retarget every reference outside the package on a copy; with `keepNetwork`, those to files of this computer only. */
export function neutraliseReferences(docx: Buffer, opts: { keepNetwork?: boolean } = {}): ReferenceAnalysis {
  return analyseReferences(docx, { mutate: true, keepNetwork: opts.keepNetwork });
}

// ---------------------------------------------------------------------------------------------------------
// What a render result says about references
// ---------------------------------------------------------------------------------------------------------

/**
 * What a render did about references in the document that point outside it, such as linked images and templates: whether network references were allowed, which ones were left out, and counts of the rest.
 */
export interface ReferenceReport {
  /** The choice that applied to this render (and to a fallback engine). */
  networkReferencesAllowed: boolean;
  /** Network references were neutralised on the render copy (always false when allowed). */
  omissions: boolean;
  omittedCount: number;
  omittedReferences: ReferenceEntry[];
  /**
   * Allowed mode: references the scan recognised and left in place. The renderer MAY have contacted them;
   * ASTra does not know whether it did, and the scan is not exhaustive.
   */
  recognisedCount?: number;
  recognisedReferences?: ReferenceEntry[];
  /** References to files of this computer that were neutralised: they are never read by a render. */
  localCount: number;
  /** Embedded or imported content that was not inspected. */
  notInspectedCount: number;
}

export function emptyReferenceReport(allowed: boolean): ReferenceReport {
  return {
    networkReferencesAllowed: allowed,
    omissions: false,
    omittedCount: 0,
    omittedReferences: [],
    localCount: 0,
    notInspectedCount: 0,
  };
}

export function buildReferenceReport(allowed: boolean, a: ReferenceAnalysis): ReferenceReport {
  const base = emptyReferenceReport(allowed);
  base.localCount = a.local.length;
  base.notInspectedCount = a.notInspected.length;
  if (allowed) {
    base.recognisedCount = a.found.length;
    base.recognisedReferences = a.found.slice(0, REFERENCE_LIST_CAP);
  } else {
    base.omissions = a.found.length > 0;
    base.omittedCount = a.found.length;
    base.omittedReferences = a.found.slice(0, REFERENCE_LIST_CAP);
  }
  return base;
}

/** One stderr/CLI line for a report, or null when there is nothing to say. */
export function describeReferenceReport(r: ReferenceReport): string | null {
  const local = r.localCount > 0 ? `${r.localCount} reference${r.localCount === 1 ? '' : 's'} to files of this computer ${r.localCount === 1 ? 'was' : 'were'} not loaded (render copy only)` : null;
  const network = describeNetwork(r);
  return local && network ? `${network}; ${local}` : (network ?? local);
}

function describeNetwork(r: ReferenceReport): string | null {
  if (r.networkReferencesAllowed) {
    if ((r.recognisedCount ?? 0) > 0) {
      return `network references allowed; the renderer may contact ${r.recognisedCount} location${r.recognisedCount === 1 ? '' : 's'} found in the document (the scan is not exhaustive)`;
    }
    return null;
  }
  if (r.omittedCount > 0) {
    return `${r.omittedCount} network reference${r.omittedCount === 1 ? ' was' : 's were'} not loaded (render copy only; the file is unchanged). Use --allow-network-references to load them`;
  }
  return null;
}
