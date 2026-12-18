import { createWordElement } from '../ooxml/ns';
import { isTitleStyle } from '../heading-style';
import { toError } from '../errors';
import { DocumentAST, Node } from '../ast';
import { BaseOperation, findNode } from './base';
import { applyCharacterStyle, applyParagraphProps, applyRunProps, type StyleProperties } from './style';
import { requireTwips } from '../operation-schema';
import { sortChildrenBySchema, PPR_CHILD_ORDER as PPR_ORDER, RPR_CHILD_ORDER } from '../ooxml/schema-order';
import { takeRevisionId } from '../ooxml/revision-ids';
import { appendInSchemaOrder, PPR_CHILD_ORDER } from '../ooxml/schema-order';
import { applyTableStyleParts, ensureBooktabs, putTableStyle, TABLE_STYLE_KEYS, type TableStyleParts } from '../ooxml/table-style';

/**
 * Apply, create or change a named Word style such as Heading 1 (`action: 'namedStyle'`).
 */
export interface NamedStyleOperation extends BaseOperation {
  action: 'namedStyle';
  operation: 'apply' | 'create' | 'modify';
  styleName: string;
  target?: string | string[]; // Required for 'apply'
  /** `create`: a paragraph style (the default), a character style or a table style. */
  kind?: 'paragraph' | 'character' | 'table';
  /** A table style: its lines, the look of its header row and the fill of every other row. */
  tableBorders?: TableStyleParts['tableBorders'];
  headerRow?: TableStyleParts['headerRow'];
  bandFill?: string;
  /** `create`, `modify`: the style that this one builds on; the formatting it does not set comes from there. */
  basedOn?: string;
  /** `create`, `modify`: the paragraph style that follows a paragraph of this style when a person presses Enter. */
  next?: string;
  /** `create`, `modify`: the formatting of the style, with the keys of the `style` operation. */
  properties?: StyleProperties;
  /** With a character style: the words of the paragraph that take it. */
  match?: string;
  matchAll?: boolean;
  matchCase?: boolean;
}

/** The style sheet's id for a style named by id or by display name, and its type. A name that the sheet does not have is taken without its spaces. */
/** The character style of the document that `name` means, by id or by the name with or without spaces; it throws when there is none. */
export function requireCharacterStyle(parser: StyleSheet | undefined, name: string): string {
  const { id } = findStyle(parser, name);
  const all = Array.from(parser?.getStylesDom()?.getElementsByTagName('w:style') ?? []).filter((el) => el.getAttribute('w:type') === 'character');
  const ids = all.map((el) => el.getAttribute('w:styleId') ?? '');
  const found = ids.find((d) => d.toLowerCase() === id.toLowerCase());
  if (found) return found;
  throw toError('E_VALIDATION', `'${name}' is not a character style of this document.`, `Name one of its character styles: ${ids.filter(Boolean).join(', ')}.`);
}

/** The id of the paragraph style that `name` means, for a paragraph that is being written. A heading level is defined when missing. */
export function requireParagraphStyle(parser: StyleSheet | undefined, name: string): string {
  const styles = parser?.getStylesDom() ?? null;
  ensureHeadingStyle(styles, name);
  const { id } = findStyle(parser, name);
  const all: Element[] = Array.from(styles?.getElementsByTagName('w:style') ?? []);
  // A document without a style sheet has nothing to check against.
  if (all.length === 0 || all.some((el) => el.getAttribute('w:styleId') === id && (el.getAttribute('w:type') ?? 'paragraph') === 'paragraph')) return id;
  const ids = all.filter((el) => (el.getAttribute('w:type') ?? 'paragraph') === 'paragraph').map((el) => el.getAttribute('w:styleId'));
  throw toError('E_VALIDATION', `'${name}' is not a paragraph style of this document.`, `Name one of its paragraph styles: ${ids.filter(Boolean).join(', ')}.`);
}

function findStyle(parser: StyleSheet | undefined, name: string): { id: string; type: string } {
  const compact = name.replace(/\s+/g, '');
  const declared = parser ? parser.getStyleIds() : [];
  const id = declared.find((d) => d === name) ?? declared.find((d) => String(d || '').replace(/\s+/g, '').toLowerCase() === compact.toLowerCase()) ?? compact;
  const style = Array.from(parser?.getStylesDom()?.getElementsByTagName('w:style') ?? []).find((el) => el.getAttribute('w:styleId') === id);
  return { id, type: style?.getAttribute('w:type') || 'paragraph' };
}

/** Adds `Heading1` to `Heading6` to the style sheet when it is named and missing: bold, kept with the next paragraph, at its outline level. */
function ensureHeadingStyle(styles: Document | null, name: string): void {
  const level = Number(/^heading\s*([1-6])$/i.exec(name)?.[1]);
  if (!styles || !level) return;
  const id = `Heading${level}`;
  const defined = Array.from(styles.getElementsByTagName('w:style'));
  if (defined.some((s) => s.getAttribute('w:styleId')?.toLowerCase() === id.toLowerCase() || s.getElementsByTagName('w:name')[0]?.getAttribute('w:val')?.toLowerCase() === `heading ${level}`)) return;
  const make = (tag: string, val?: string, children: Element[] = []): Element => {
    const el = createWordElement(styles, tag);
    if (val !== undefined) el.setAttribute('w:val', val);
    for (const child of children) el.appendChild(child);
    return el;
  };
  const size = String([32, 28, 26, 24, 22, 22][level - 1]);
  const style = make('w:style', undefined, [
    make('w:name', `heading ${level}`),
    make('w:basedOn', 'Normal'),
    make('w:next', 'Normal'),
    make('w:qFormat'),
    make('w:pPr', undefined, [make('w:keepNext'), make('w:outlineLvl', String(level - 1))]),
    make('w:rPr', undefined, [make('w:b'), make('w:sz', size), make('w:szCs', size)]),
  ]);
  style.setAttribute('w:type', 'paragraph');
  style.setAttribute('w:styleId', id);
  styles.documentElement.appendChild(style);
}

export interface StyleSheet {
  getStyleIds(): string[];
  getStylesDom(): Document | null;
}

export function executeNamedStyle(op: NamedStyleOperation, ast: DocumentAST, parser?: StyleSheet): void {
  if (op.operation === 'apply') {
    const stray = (['kind', 'basedOn', 'next', 'properties', ...TABLE_STYLE_KEYS] as const).filter((key) => op[key] !== undefined);
    if (stray.length > 0) throw toError('E_VALIDATION', `namedStyle apply does not take ${stray.join(', ')}: they describe a style that is made or changed.`, "Use operation 'create' or 'modify' for them, and 'apply' with a target to put the style on paragraphs.");
  } else if ((op.operation === 'create' || op.operation === 'modify') && (op.target !== undefined || op.match !== undefined)) {
    throw toError('E_VALIDATION', `namedStyle ${op.operation} changes the style sheet, so it takes no target or match.`, "Use operation 'apply' with a target to put a style on paragraphs.");
  }
  if (op.operation === 'apply') {
    const targets = Array.isArray(op.target) ? op.target : (op.target ? [op.target] : []);
    for (const target of targets) {
      const targetNode: Node | undefined = findNode(ast, target);
      if (!targetNode) throw new Error(`Node ${target} not found`);

      if ((targetNode.xml as Element).tagName === 'w:tbl') {
        const sheet = parser?.getStylesDom() ?? null;
        if (sheet && compactOf(String(op.styleName)).toLowerCase() === 'booktabs') ensureBooktabs(sheet);
        const found = sheet ? lookupStyle(sheet, String(op.styleName || '')) : undefined;
        if (found?.getAttribute('w:type') !== 'table') {
          const names = sheet ? namesOf(sheet, 'table') : '';
          throw toError('E_VALIDATION', `'${op.styleName}' is not a table style of this document, and a table takes a table style.`, names ? `Name one of its table styles (${names}), or Booktabs.` : 'Name Booktabs, or make a table style with namedStyle create and kind "table".');
        }
        putTableStyle(targetNode.xml as Element, found.getAttribute('w:styleId') as string);
        targetNode.version += 1;
        continue;
      }

      if ((targetNode.xml as Element).tagName !== 'w:p') {
        throw toError(
          'E_VALIDATION',
          `namedStyle.apply applies a paragraph style, but '${target}' is a ${targetNode.type} node.`,
          'Target a paragraph or a table id (see inspect_document).'
        );
      }

      const doc = targetNode.xml.ownerDocument;
      if (!doc) throw new Error(`Node ${target} has no owner document; cannot apply style '${op.styleName}'`);

      // A heading level that the document does not define yet is defined, so that the paragraph shows as a heading.
      ensureHeadingStyle(parser?.getStylesDom() ?? null, String(op.styleName || ''));
      // Word matches w:val against w:styleId (e.g. 'Heading1'), not the display name ('Heading 1').
      const { id: styleId, type } = findStyle(parser, String(op.styleName || ''));
      if (type === 'character') {
        applyCharacterStyle(targetNode.xml, targetNode.id, styleId, op, () => takeRevisionId(ast));
        targetNode.version += 1;
        continue;
      }
      if (type !== 'paragraph') {
        throw toError('E_VALIDATION', `'${op.styleName}' is a ${type} style, which namedStyle does not apply.`, type === 'table' ? 'Target a table to put a table style on it.' : 'Name a paragraph or a character style.');
      }
      if (op.match !== undefined) {
        throw toError('E_VALIDATION', `'${op.styleName}' is a paragraph style, so it cannot go on the words of match.`, "Omit match to style the whole paragraph, or name a character style such as 'Strong'.");
      }

      let pPr = targetNode.xml.getElementsByTagName('w:pPr')[0];
      if (!pPr) {
        pPr = createWordElement(doc, 'w:pPr');
        targetNode.xml.insertBefore(pPr, targetNode.xml.firstChild);
      }
      
      let pStyle = pPr.getElementsByTagName('w:pStyle')[0];
      if (!pStyle) {
        pStyle = createWordElement(doc, 'w:pStyle');
        pPr.appendChild(pStyle);
      }
      pStyle.setAttribute('w:val', styleId);

      // Headings stay with the text that follows: keep them glued to the
      // next paragraph so a heading is never stranded at a page bottom.
      // Additive only (an existing keepNext is left alone) and placed in
      // schema order. The save-time typography pass keeps this invariant
      // for headings arriving through other paths.
      const headingLike =
        /^heading\s*\d/i.test(styleId) ||
        /^heading\d/i.test(styleId) ||
        isTitleStyle(styleId.toLowerCase()) ||
        /^subtitle/i.test(styleId) ||
        pPr.getElementsByTagName('w:outlineLvl').length > 0;
      if (headingLike) {
        let hasKeepNext = false;
        for (let i = 0; i < pPr.childNodes.length; i++) {
          const c = pPr.childNodes[i] as unknown as Element;
          if ((c as unknown as { nodeType?: number }).nodeType === 1 && c.tagName === 'w:keepNext') {
            hasKeepNext = true;
            break;
          }
        }
        if (!hasKeepNext) {
          appendInSchemaOrder(pPr, createWordElement(doc, 'w:keepNext'), PPR_CHILD_ORDER);
        }
      }

      targetNode.metadata.namedStyle = styleId;
      targetNode.version += 1;
    }
  } else if (op.operation === 'create' || op.operation === 'modify') {
    executeStyleEdit(op, parser);
  } else {
    throw new Error(`namedStyle.${String(op.operation)} is not supported yet`);
  }
}


/** Keys that format a run: a character style takes these only. */
const RUN_KEYS = ['bold', 'italic', 'underline', 'strikethrough', 'doubleStrikethrough', 'vertAlign', 'color', 'fontSize', 'sz', 'fontFamily', 'highlight', 'caps', 'smallCaps', 'letterSpacing'];
/** Keys that format a paragraph. */
const PARAGRAPH_KEYS = ['alignment', 'lineSpacing', 'lineRule', 'spacingBefore', 'spacingAfter', 'indentLeft', 'indentRight', 'indentFirstLine', 'indentHanging', 'borderBottom', 'borderTop', 'borderLeft', 'borderRight', 'borderBox', 'fill', 'tabStops', 'keepWithNext', 'keepLines', 'pageBreakBefore', 'contextualSpacing'];
/** What a style may name after it, in the order of the schema, before its formatting. */
const BEFORE_FORMATTING = ['w:rPr', 'w:tblPr', 'w:trPr', 'w:tcPr', 'w:tblStylePr'];

const compactOf = (name: string): string => name.replace(/\s+/g, '');

/** The style of the sheet that `name` means: its id, the id without spaces, or its display name. */
function lookupStyle(styles: Document, name: string): Element | undefined {
  const all = Array.from(styles.getElementsByTagName('w:style'));
  const lower = name.toLowerCase();
  const compact = compactOf(name).toLowerCase();
  return (
    all.find((el) => el.getAttribute('w:styleId') === name) ??
    all.find((el) => (el.getAttribute('w:styleId') ?? '').toLowerCase() === compact) ??
    all.find((el) => el.getElementsByTagName('w:name')[0]?.getAttribute('w:val')?.toLowerCase() === lower)
  );
}

const namesOf = (styles: Document, type: string): string => Array.from(styles.getElementsByTagName('w:style')).filter((el) => el.getAttribute('w:type') === type).map((el) => el.getAttribute('w:styleId')).filter(Boolean).join(', ');

/** The child `tag` of a style, made in its place in the schema when the style has none. */
function formattingOf(style: Element, tag: 'w:pPr' | 'w:rPr'): Element {
  const found = Array.from(style.childNodes as unknown as ArrayLike<Element>).find((n) => n.nodeType === 1 && n.tagName === tag);
  if (found) return found;
  const el = createWordElement(style.ownerDocument!, tag);
  const after = tag === 'w:pPr' ? BEFORE_FORMATTING : BEFORE_FORMATTING.slice(1);
  const before = Array.from(style.childNodes as unknown as ArrayLike<Element>).find((n) => n.nodeType === 1 && after.includes(n.tagName));
  style.insertBefore(el, before ?? null);
  return el;
}

/** Sets the link to another style (`w:basedOn`, `w:next`) in its place: after the name and the links that come before it. */
function setLink(style: Element, tag: 'w:basedOn' | 'w:next', id: string): void {
  const doc = style.ownerDocument!;
  let el = Array.from(style.childNodes as unknown as ArrayLike<Element>).find((n) => n.nodeType === 1 && n.tagName === tag);
  if (!el) {
    el = createWordElement(doc, tag);
    const order = ['w:name', 'w:aliases', 'w:basedOn', 'w:next'];
    const idx = order.indexOf(tag);
    const before = Array.from(style.childNodes as unknown as ArrayLike<Element>).find((n) => n.nodeType === 1 && !order.slice(0, idx + 1).includes(n.tagName) );
    style.insertBefore(el, before ?? null);
  }
  el.setAttribute('w:val', id);
}

/** Creates a style, or changes the formatting and the links of one that the sheet has. */
function executeStyleEdit(op: NamedStyleOperation, parser?: StyleSheet): void {
  const styles = parser?.getStylesDom() ?? null;
  if (!styles) throw toError('E_VALIDATION', 'this document has no style sheet to put a style in.', 'Open a Word document, or create one with new_document.');
  const name = String(op.styleName ?? '').trim();
  const props = (op.properties ?? {}) as Record<string, unknown>;
  const parts = Object.fromEntries(TABLE_STYLE_KEYS.filter((key) => op[key] !== undefined).map((key) => [key, op[key]])) as TableStyleParts;
  const unknown = Object.keys(props).filter((key) => !RUN_KEYS.includes(key) && !PARAGRAPH_KEYS.includes(key));
  if (unknown.length > 0) {
    throw toError('E_VALIDATION', `a style does not take ${unknown.map((k) => `"${k}"`).join(', ')}.`, `Use the keys of the style operation that format text: ${[...RUN_KEYS, ...PARAGRAPH_KEYS].join(', ')}.`);
  }
  const creating = op.operation === 'create';
  let style = lookupStyle(styles, name);
  let kind: 'paragraph' | 'character' | 'table';
  if (creating) {
    kind = op.kind ?? 'paragraph';
    const id = compactOf(name);
    if (!/^[A-Za-z][A-Za-z0-9_-]{0,63}$/.test(id)) throw toError('E_VALIDATION', `"${name}" cannot name a style.`, 'Start with a letter, then use letters, digits, spaces, hyphens and underscores (64 characters at most).');
    if (style) throw toError('E_VALIDATION', `the document already has a style named "${name}" (${style.getAttribute('w:styleId')}).`, `To change it, use namedStyle modify; to make another, give it another name.`);
  } else {
    if (!style) throw toError('E_NOT_FOUND', `the document has no style named "${name}".`, `Name a style of the document, or use namedStyle create. Paragraph styles: ${namesOf(styles, 'paragraph')}.`);
    const type = style.getAttribute('w:type') ?? 'paragraph';
    if (type !== 'paragraph' && type !== 'character' && type !== 'table') throw toError('E_VALIDATION', `"${name}" is a ${type} style, which namedStyle modify does not change.`, 'Name a paragraph, character or table style.');
    if (op.kind !== undefined && op.kind !== type) throw toError('E_VALIDATION', `"${name}" is a ${type} style, not a ${op.kind} style.`, 'Leave kind out when you modify a style.');
    kind = type;
  }
  if (kind !== 'table' && Object.keys(parts).length > 0) {
    throw toError('E_VALIDATION', `${Object.keys(parts).join(', ')} describe a table style, and "${name}" is a ${kind} style.`, "Leave them out, or create the style with kind 'table'.");
  }
  if (kind === 'table' && op.next !== undefined) throw toError('E_VALIDATION', 'a table style has no style that follows it.', 'Leave next out.');
  if (kind === 'character') {
    const paragraphKeys = Object.keys(props).filter((key) => PARAGRAPH_KEYS.includes(key));
    if (paragraphKeys.length > 0) throw toError('E_VALIDATION', `a character style formats words, so it does not take ${paragraphKeys.map((k) => `"${k}"`).join(', ')}.`, 'Use run keys such as bold, italic, color, fontSize, fontFamily, or make a paragraph style.');
    if (op.next !== undefined) throw toError('E_VALIDATION', 'a character style has no style that follows it.', 'Leave next out, or make a paragraph style.');
  }
  const linked = (key: 'basedOn' | 'next', value: string | undefined): string | undefined => {
    if (value === undefined) return undefined;
    const target = lookupStyle(styles, value);
    if (!target || target.getAttribute('w:type') !== kind) throw toError('E_VALIDATION', `${key} "${value}" is not a ${kind} style of this document.`, `Name one of: ${namesOf(styles, kind)}.`);
    const id = target.getAttribute('w:styleId')!;
    if (key === 'basedOn' && style) {
      // A style that builds on itself, or on one that builds on it, would loop.
      for (let at: Element | undefined = target, steps = 0; at && steps < 64; steps++) {
        if (at === style) throw toError('E_VALIDATION', `"${name}" cannot be based on "${value}": that style is built on it.`, 'Pick a style that does not depend on this one.');
        const up = at.getElementsByTagName('w:basedOn')[0]?.getAttribute('w:val');
        at = up ? lookupStyle(styles, up) : undefined;
      }
    }
    return id;
  };
  const builtOn = { paragraph: 'Normal', character: 'DefaultParagraphFont', table: 'TableNormal' }[kind];
  const basedOn = linked('basedOn', op.basedOn ?? (creating && lookupStyle(styles, builtOn) ? builtOn : undefined));
  const next = linked('next', op.next);
  if (!creating && Object.keys(props).length === 0 && Object.keys(parts).length === 0 && basedOn === undefined && next === undefined) {
    throw toError('E_VALIDATION', 'namedStyle modify sets nothing, so nothing would change.', 'Give properties, basedOn or next.');
  }

  if (creating) {
    const el = createWordElement(styles, 'w:style');
    el.setAttribute('w:type', kind);
    el.setAttribute('w:customStyle', '1');
    el.setAttribute('w:styleId', compactOf(name));
    const label = createWordElement(styles, 'w:name');
    label.setAttribute('w:val', name);
    el.appendChild(label);
    el.appendChild(createWordElement(styles, 'w:qFormat'));
    styles.documentElement.appendChild(el);
    style = el;
  }
  const target = style!;
  if (basedOn !== undefined) setLink(target, 'w:basedOn', basedOn);
  if (next !== undefined) setLink(target, 'w:next', next);

  // Lengths only: a style belongs to no page, so a percentage or "margin" has nothing to count from.
  const lengthOnly = (field: string, value: unknown): string => {
    if (typeof value === 'string' && (/%$/.test(value.trim()) || value.trim() === 'margin')) {
      throw toError('E_VALIDATION', `${field} "${value}" depends on the page, and a style has none.`, 'Give the indent as a length such as "0.5in" or "36pt", or set it on the paragraph with the style operation.');
    }
    return String(requireTwips(field, value as number | string));
  };
  const typed = props as StyleProperties;
  try {
  if (PARAGRAPH_KEYS.some((key) => props[key] !== undefined)) {
    const pPr = formattingOf(target, 'w:pPr');
    applyParagraphProps(styles, pPr, typed, lengthOnly);
    sortChildrenBySchema(pPr, PPR_ORDER);
    if (!pPr.firstChild) pPr.parentNode?.removeChild(pPr);
  }
  if (RUN_KEYS.some((key) => props[key] !== undefined)) {
    const rPr = formattingOf(target, 'w:rPr');
    applyRunProps(styles, target, typed);
    sortChildrenBySchema(rPr, RPR_CHILD_ORDER);
    if (!rPr.firstChild) rPr.parentNode?.removeChild(rPr);
  }
  if (kind === 'table') applyTableStyleParts(target, parts);
  } catch (err) {
    // A style that was just made is not left half-formatted.
    if (creating) target.parentNode?.removeChild(target);
    throw err;
  }
}
