/**
 * Picture places: a picture with the bookmark `astra_slot_<name>` around its run, which `fill` and `image` `replace` give a new picture.
 * Every place has a mark of its own (`astra_slot_logo`, `astra_slot_logo__2`), and all the places of one name are filled together.
 * Word's "Change Picture" keeps the bookmark and the name of the drawing, which holds the size of the place.
 */
import * as crypto from 'crypto';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import type { DocumentAST, Node, Section } from '../ast';
import { toError } from '../errors';
import { assertNoXxe } from '../ooxml/xxe-guard';
import { allocateNextDrawingDocPrId, createRelationshipsElement, createWordElement } from '../ooxml/ns';
import { takeRevisionId } from '../ooxml/revision-ids';
import { trackDeletedDrawing } from '../ooxml/tracked-marks';
import { decodeImagePixels } from '../compose/assets';
import type { DocxParser } from '../parser';
import { RelationshipsManipulator } from '../manipulators/relationships';
import { revisionStampOf, trackingRequested } from '../tracking-policy';
import { findNode, tableCellParagraphs, validateVersion, type BaseOperation } from './base';
import { decodeImageBytes, declareImageType } from './image';
import { readImageFileBytes } from './image-file';
import { SAMPLE_LOGO } from './sample-logo';
import { SLOT_BOOKMARK_PREFIX } from './placeholder';

/** A picture slot leaves room for the number of a further place in the 40 characters Word keeps of a bookmark name. */
export const PICTURE_NAME_MAX = 26;
/** The size of a place made for the sample logo when the caller gives none: 1.5 by 0.6 inches. */
export const SAMPLE_LOGO_SIZE = { width: 1_371_600, height: 548_640 };

const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const PLACE_SIZE = / place (\d+)x(\d+)$/;

/** Where a new picture comes from. Exactly one of the three. */
export interface PictureSource {
  filePath?: string;
  fileData?: string;
  sample?: 'logo';
}

/** One picture place, as `inspect_document` lists it. */
export interface PicturePlace {
  slot: string;
  mark: string;
  /** What `name@target` and `image` `replace` take: a paragraph id or a table cell address. */
  target?: string;
  part: string;
  kind: 'paragraph' | 'cell' | 'header' | 'footer';
  /** True while the place still holds the sample picture. */
  sample: boolean;
}

interface Picture extends Omit<PicturePlace, 'slot' | 'mark'> {
  slot?: string;
  mark?: string;
  drawing: Element;
  paragraph: Element;
  /** The body node that holds it; absent in a header or footer. */
  node?: Node;
  section?: Section;
}

interface Opened {
  pictures: Picture[];
  /** The tree of each header and footer part that was read. */
  parts: Map<string, Document>;
}

const slotOfMark = (name: string): string => name.slice(SLOT_BOOKMARK_PREFIX.length).replace(/__\d+$/, '');
const relsOf = (part: string): string => part.replace(/([^/]+)$/, '_rels/$1.rels');
const isHeaderOrFooter = (name: string): boolean => /^word\/(header|footer)\d*\.xml$/.test(name);

/** The pictures of one paragraph that are in the document (not deleted, not the fallback copy), each with the slot bookmark around it. */
function drawingsOf(paragraph: Element): { drawing: Element; mark?: string }[] {
  const out: { drawing: Element; mark?: string }[] = [];
  const open = new Map<string, string>();
  const visit = (node: Element): void => {
    for (let child = node.firstChild; child; child = child.nextSibling) {
      if (child.nodeType !== 1) continue;
      const el = child as Element;
      if (el.tagName === 'w:bookmarkStart') {
        const name = el.getAttribute('w:name') ?? '';
        if (name.startsWith(SLOT_BOOKMARK_PREFIX)) open.set(el.getAttribute('w:id') ?? '', name);
      } else if (el.tagName === 'w:bookmarkEnd') open.delete(el.getAttribute('w:id') ?? '');
      else if (el.tagName === 'w:drawing') {
        if (el.getElementsByTagName('a:blip').length === 0 || el.getElementsByTagName('w:txbxContent').length > 0) continue;
        const marks = [...open.values()];
        out.push({ drawing: el, ...(marks.length > 0 ? { mark: marks[marks.length - 1] } : {}) });
      } else if (el.tagName !== 'w:del' && el.tagName !== 'w:moveFrom' && el.tagName !== 'w:pPr' && el.tagName !== 'mc:Fallback' && el.tagName !== 'w:txbxContent') visit(el);
    }
  };
  visit(paragraph);
  return out;
}

function blipTarget(picture: Picture, ast: DocumentAST, parser: DocxParser): string | undefined {
  const rId = (picture.drawing.getElementsByTagName('a:blip')[0] as Element).getAttribute('r:embed');
  if (!rId) return undefined;
  if (picture.part === 'word/document.xml' && ast.relationships[rId]) return ast.relationships[rId].target;
  const xml = parser.getZipAdapter().readTextOrNull(relsOf(picture.part));
  if (!xml) return undefined;
  const rels = new DOMParser().parseFromString(xml, 'text/xml');
  return Array.from(rels.getElementsByTagName('Relationship')).find((el) => el.getAttribute('Id') === rId)?.getAttribute('Target') ?? undefined;
}

function holdsSample(picture: Picture, ast: DocumentAST, parser: DocxParser): boolean {
  const target = blipTarget(picture, ast, parser);
  if (!target) return false;
  const path = `word/${target.replace(/^\/?word\//, '')}`;
  const bytes = ast.mediaFiles?.[path.replace(/^word\/media\//, '')] ?? parser.getZipAdapter().readBuffer?.(path);
  return !!bytes && Buffer.from(bytes).equals(Buffer.from(SAMPLE_LOGO, 'base64'));
}

/** Every picture of the body, then of the headers and footers. */
function openPictures(ast: DocumentAST, parser: DocxParser): Opened {
  const pictures: Picture[] = [];
  const parts = new Map<string, Document>();
  const add = (paragraph: Element, rest: Omit<Picture, 'drawing' | 'paragraph' | 'slot' | 'mark' | 'sample'>): void => {
    for (const found of drawingsOf(paragraph)) {
      pictures.push({ ...rest, drawing: found.drawing, paragraph, sample: false, ...(found.mark ? { mark: found.mark, slot: slotOfMark(found.mark) } : {}) });
    }
  };
  for (const section of ast.sections) {
    for (const node of section.nodes) {
      const el = node.xml as Element | undefined;
      if (!el || typeof el.getElementsByTagName !== 'function' || el.getElementsByTagName('w:drawing').length === 0) continue;
      const base = { part: 'word/document.xml', node, section };
      if (el.tagName !== 'w:tbl') {
        const paragraphs = el.tagName === 'w:p' ? [el] : Array.from(el.getElementsByTagName('w:p'));
        for (const p of paragraphs) add(p, { ...base, target: node.id, kind: 'paragraph' });
        continue;
      }
      const addresses = new Map(tableCellParagraphs(node).map((c) => [c.paragraph, c.address] as const));
      for (const p of Array.from(el.getElementsByTagName('w:p'))) {
        const id = addresses.get(p)?.replace(/:p\d+$/, '') ?? p.getAttribute('data-astra-id') ?? p.getAttribute('w14:paraId') ?? undefined;
        add(p, { ...base, ...(id ? { target: id } : {}), kind: 'cell' });
      }
    }
  }
  const zip = parser.getZipAdapter();
  const ids = new Map(parser.getHeaderFooterParagraphIds().map((p) => [p.part, p.ids] as const));
  for (const part of (zip.entryNames?.() ?? []).filter(isHeaderOrFooter).sort((a, b) => a.localeCompare(b, 'en', { numeric: true }))) {
    const xml = zip.readTextOrNull(part);
    if (!xml || !xml.includes('<w:drawing')) continue;
    const dom = new DOMParser().parseFromString(xml, 'text/xml');
    parts.set(part, dom);
    Array.from(dom.getElementsByTagName('w:p')).forEach((p, index) => {
      const id = ids.get(part)?.[index];
      add(p, { part, ...(id ? { target: id } : {}), kind: part.startsWith('word/header') ? 'header' : 'footer' });
    });
  }
  for (const picture of pictures) if (picture.mark) picture.sample = holdsSample(picture, ast, parser);
  return { pictures, parts };
}

const listing = (p: Picture): PicturePlace => ({ slot: p.slot!, mark: p.mark!, ...(p.target !== undefined ? { target: p.target } : {}), part: p.part, kind: p.kind, sample: p.sample });

/** The picture places of the document, filled or not. */
export function listPicturePlaces(parser: DocxParser, ast: DocumentAST): PicturePlace[] {
  const zip = parser.getZipAdapter();
  const inBody = ast.sections.some((s) => s.nodes.some((n) => {
    const el = n.xml as Element | undefined;
    return !!el && typeof el.getElementsByTagName === 'function' && el.getElementsByTagName('w:drawing').length > 0;
  }));
  if (!inBody && !(zip.entryNames?.() ?? []).some((name) => isHeaderOrFooter(name) && zip.readTextOrNull(name)?.includes(SLOT_BOOKMARK_PREFIX))) return [];
  return openPictures(ast, parser).pictures.filter((p) => p.mark).map(listing);
}

/** The name of the drawing of a place, which keeps the size a new picture has to fit into. */
export const placeDrawingName = (width: number, height: number): string => `Picture place ${width}x${height}`;

/** The mark and bookmark id of a new place called `name`; refuses a name that words already hold. */
export function newPicturePlace(parser: DocxParser, ast: DocumentAST, name: string): { mark: string; bookmarkId: number } {
  if (!/^[A-Za-z0-9_]+$/.test(name) || name.length > PICTURE_NAME_MAX || name.includes('__')) {
    throw toError('E_VALIDATION', `'${name.slice(0, 40)}' is not a name for a picture place`, `use letters, digits and _, at most ${PICTURE_NAME_MAX} characters, without "__" (for example logo).`);
  }
  const zip = parser.getZipAdapter();
  const trees = [parser.getDocumentDom(), ...(zip.entryNames?.() ?? [])
    .filter((entry) => /^word\/(header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(entry))
    .map((entry) => new DOMParser().parseFromString(zip.readText(entry), 'text/xml'))];
  const starts = trees.flatMap((tree) => Array.from(tree?.getElementsByTagName('w:bookmarkStart') ?? []));
  const wanted = `${SLOT_BOOKMARK_PREFIX}${name}`.toLowerCase();
  const places = new Set(listPicturePlaces(parser, ast).map((p) => p.mark.toLowerCase()));
  const used = new Set<string>();
  for (const start of starts) {
    const mark = (start.getAttribute('w:name') ?? '').toLowerCase();
    if (mark !== wanted && !(mark.startsWith(`${wanted}__`) && /^\d+$/.test(mark.slice(wanted.length + 2)))) continue;
    if (!places.has(mark)) throw toError('E_VALIDATION', `the placeholder name "${name}" is already in this document`, 'give the picture place another name: a name stands for words or for pictures, not both.');
    used.add(mark);
  }
  let mark = `${SLOT_BOOKMARK_PREFIX}${name}`;
  for (let n = 2; used.has(mark.toLowerCase()); n++) mark = `${SLOT_BOOKMARK_PREFIX}${name}__${n}`;
  const bookmarkId = starts.reduce((highest, start) => Math.max(highest, Number(start.getAttribute('w:id')) || 0), 0) + 1;
  return { mark, bookmarkId };
}

/** The bytes of a new picture and their format. A file is read inside the allowed folder, like any picture that is inserted. */
export function pictureBytes(source: PictureSource, allowedDir?: string): { bytes: Buffer; ext: string; contentType: string } {
  const given = [source.filePath, source.fileData, source.sample].filter((v) => v !== undefined && v !== '');
  if (given.length !== 1) throw toError('E_VALIDATION', 'a picture comes from exactly one of filePath, fileData and sample', 'pass filePath with a file inside allowedDir, fileData with base64 bytes, or sample:"logo".');
  let bytes: Buffer;
  if (source.filePath) bytes = readImageFileBytes(source.filePath, allowedDir);
  else {
    const data = (source.sample ? SAMPLE_LOGO : source.fileData!).trim().replace(/^data:image\/[\w.+-]+;base64,/i, '');
    if (!/^[A-Za-z0-9+/=\s]+$/.test(data)) throw toError('E_VALIDATION', 'Invalid image data string.', 'Provide image as data: URL or base64 string');
    bytes = Buffer.from(data, 'base64');
  }
  return { bytes, ...decodeImageBytes(bytes, 'use a real png, jpg, gif, webp, bmp, tiff or svg picture') };
}

/** The size of a new picture: as large as fits in the place, with its own proportions. */
function fitted(drawing: Element, px: { widthPx: number; heightPx: number } | undefined | null): { width: number; height: number; box: { width: number; height: number } } {
  const extent = drawing.getElementsByTagName('wp:extent')[0] as Element;
  const named = PLACE_SIZE.exec((drawing.getElementsByTagName('wp:docPr')[0] as Element | undefined)?.getAttribute('name') ?? '');
  const box = { width: Number(named?.[1] ?? extent.getAttribute('cx')), height: Number(named?.[2] ?? extent.getAttribute('cy')) };
  if (!px || !(px.widthPx > 0) || !(px.heightPx > 0)) return { ...box, box };
  const scale = Math.min(box.width / px.widthPx, box.height / px.heightPx);
  return { width: Math.max(1, Math.round(px.widthPx * scale)), height: Math.max(1, Math.round(px.heightPx * scale)), box };
}

function setPicture(drawing: Element, rId: string, size: ReturnType<typeof fitted>, altText: string | undefined): void {
  const blip = drawing.getElementsByTagName('a:blip')[0] as Element;
  blip.setAttribute('r:embed', rId);
  blip.removeAttribute('r:link');
  // An extension of the old picture (such as its SVG form) would still be what a viewer shows, and a crop belongs to the old picture.
  while (blip.firstChild) blip.removeChild(blip.firstChild);
  for (const crop of Array.from(drawing.getElementsByTagName('a:srcRect'))) crop.parentNode!.removeChild(crop);
  for (const el of [...Array.from(drawing.getElementsByTagName('wp:extent')), ...Array.from(drawing.getElementsByTagName('a:ext'))]) {
    if (!el.hasAttribute('cx')) continue;
    el.setAttribute('cx', String(size.width));
    el.setAttribute('cy', String(size.height));
  }
  const docPr = drawing.getElementsByTagName('wp:docPr')[0] as Element | undefined;
  if (!docPr) return;
  docPr.setAttribute('name', placeDrawingName(size.box.width, size.box.height));
  if (altText !== undefined) {
    docPr.setAttribute('descr', altText);
    docPr.setAttribute('title', altText);
  }
}

/** Puts the picture into the package for this part and returns the relationship id that reaches it from there. */
function addPicture(ast: DocumentAST, parser: DocxParser, part: string, picture: { bytes: Buffer; ext: string; contentType: string }): string {
  const zip = parser.getZipAdapter();
  const hash = crypto.createHash('sha256').update(picture.bytes).digest('hex').slice(0, 8);
  const taken = new Set([...Object.keys(ast.mediaFiles ?? {}), ...(zip.entryNames?.() ?? []).map((n) => n.replace(/^word\/media\//, ''))]);
  let file = `image_${hash}.${picture.ext}`;
  for (let n = 2; taken.has(file); n++) file = `image_${hash}_${n}.${picture.ext}`;
  zip.writeBuffer(`word/media/${file}`, picture.bytes);
  declareImageType(zip, picture.ext, picture.contentType);
  const path = relsOf(part);
  const xml = zip.readTextOrNull(path) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${RELS_NS}"></Relationships>`;
  assertNoXxe(xml, path);
  const rels = new DOMParser().parseFromString(xml, 'text/xml');
  let rId: string;
  if (part === 'word/document.xml') rId = new RelationshipsManipulator(ast).addMedia(file, picture.bytes);
  else {
    const used = new Set(Array.from(rels.getElementsByTagName('Relationship')).map((el) => el.getAttribute('Id')));
    let n = 1;
    while (used.has(`rId${n}`)) n++;
    rId = `rId${n}`;
  }
  const made = createRelationshipsElement(rels, 'Relationship');
  made.setAttribute('Id', rId);
  made.setAttribute('Type', IMAGE_REL);
  made.setAttribute('Target', `media/${file}`);
  rels.documentElement.appendChild(made);
  zip.writeText(path, new XMLSerializer().serializeToString(rels));
  return rId;
}

type Stamped = BaseOperation & { trackChanges?: boolean; author?: string; date?: string };

/** Changes the picture of one drawing. With Track Changes the old picture stays, marked deleted, and the new one is marked inserted. */
function change(found: Picture, opened: Opened, ast: DocumentAST, parser: DocxParser, op: Stamped, source: { bytes: Buffer; ext: string; contentType: string }, altText: string | undefined): number[] {
  const rId = addPicture(ast, parser, found.part, source);
  const size = fitted(found.drawing, decodeImagePixels(source.bytes, source.ext));
  const revisionIds: number[] = [];
  let drawing = found.drawing;
  if (trackingRequested(op, ast.settings.trackChanges)) {
    const stamp = revisionStampOf(op, ast.settings.defaultAuthor);
    const doc = drawing.ownerDocument!;
    const fresh = drawing.cloneNode(true) as Element;
    const run = drawing.parentNode as Element;
    const props = Array.from(run.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).nodeName === 'w:rPr');
    const made = createWordElement(doc, 'w:r');
    if (props) made.appendChild(props.cloneNode(true));
    made.appendChild(fresh);
    const next = (): number => takeRevisionId(ast);
    revisionIds.push(trackDeletedDrawing(drawing, { author: stamp.author, date: stamp.date, next }));
    const removed = drawing.parentNode!.parentNode as Element;
    const inserted = createWordElement(doc, 'w:ins');
    const id = next();
    inserted.setAttribute('w:id', String(id));
    inserted.setAttribute('w:author', stamp.author);
    if (stamp.date) inserted.setAttribute('w:date', stamp.date);
    inserted.appendChild(made);
    removed.parentNode!.insertBefore(inserted, removed.nextSibling);
    revisionIds.push(id);
    const newId = String(allocateNextDrawingDocPrId(parser.getDocumentDom(), parser.highestHeaderFooterDrawingId() + 1));
    for (const tag of ['wp:docPr', 'pic:cNvPr']) for (const el of Array.from(fresh.getElementsByTagName(tag))) el.setAttribute('id', newId);
    drawing = fresh;
  }
  setPicture(drawing, rId, size, altText);
  if (found.node && found.section) {
    found.node.version += 1;
    found.section.version += 1;
  } else {
    const root = opened.parts.get(found.part)!.documentElement;
    parser.getZipAdapter().writeText(found.part, new XMLSerializer().serializeToString(found.drawing.ownerDocument!));
    for (const map of [ast.headers, ast.footers]) {
      for (const [relId, entry] of Object.entries(map)) {
        const rel = ast.relationships[relId];
        if (rel && `word/${rel.target.replace(/^\/?word\//, '')}` === found.part) map[relId] = { ...entry, xml: root };
      }
    }
  }
  return revisionIds;
}

/** `image` `replace`: a new picture for the one at `target`, inside the size it has there. */
export function executeReplacePicture(op: BaseOperation, ast: DocumentAST, parser: DocxParser | undefined, allowedDir?: string): { revisionIds?: number[] } {
  if (!parser) throw toError('E_STATE', 'image replace needs the whole document.', 'open the document from a file or a buffer.');
  const fields = op as unknown as Stamped & PictureSource & { target?: string; altText?: string; width?: unknown; height?: unknown; wrapMode?: unknown };
  if (!fields.target) throw toError('E_VALIDATION', 'image replace requires a target', "pass { action:'image', operation:'replace', target:'<id of the paragraph that holds the picture>', filePath }.");
  if (fields.width !== undefined || fields.height !== undefined || fields.wrapMode !== undefined) {
    throw toError('E_VALIDATION', 'image replace keeps the size and the wrapping of the picture', 'change them afterwards with image resize or setWrap.');
  }
  // Read before anything changes, so that a wrong file leaves the document as it was.
  const source = pictureBytes(fields, allowedDir);
  const opened = openPictures(ast, parser);
  const there = opened.pictures.filter((p) => p.target === fields.target);
  if (there.length === 0) {
    throw toError(findNode(ast, fields.target) ? 'E_VALIDATION' : 'E_NOT_FOUND', `no picture at "${fields.target}"`, 'target the paragraph or table cell that holds it; inspect_document marks such blocks [IMG] and lists picture places with their targets.');
  }
  if (there.length > 1) {
    const names = there.filter((p) => p.slot).map((p) => `${p.slot}@${fields.target}`);
    throw toError('E_VALIDATION', `"${fields.target}" holds ${there.length} pictures`, names.length > 0 ? `name one place with fill, such as "${names[0]}".` : 'delete it and insert the new picture.');
  }
  if (there[0].node) validateVersion(there[0].node, op.expectedVersion);
  const revisionIds = change(there[0], opened, ast, parser, fields, source, fields.altText);
  return revisionIds.length > 0 ? { revisionIds } : {};
}

/** Gives the place with this mark a new picture, for `fill`. */
export function fillPicturePlace(mark: string, value: PictureSource, op: Stamped, ast: DocumentAST, parser: DocxParser, allowedDir?: string): number[] {
  const source = pictureBytes(value, allowedDir);
  const opened = openPictures(ast, parser);
  const found = opened.pictures.find((p) => p.mark === mark);
  return found ? change(found, opened, ast, parser, op, source, undefined) : [];
}
