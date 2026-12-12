/**
 * The look of a style guide, written into the styles of a document that is made from a Word file. The file gives the structure and every look that
 * the guide says nothing about. The guide wins for every key that it sets, and the list of what changed goes back to the caller.
 */
import type { StyleGuideConfig } from './types';
import { templateLookOf } from './template-look';
import { applyGuideHeadingStyles } from './apply-headings';
import { createWordElement } from '../ooxml/ns';
import { PPR_CHILD_ORDER, RPR_CHILD_ORDER, sortChildrenBySchema } from '../ooxml/schema-order';

/** The children of a style that must stay after the one that is added. */
const TABLE_LOOK: readonly string[] = ['w:tblPr', 'w:trPr', 'w:tcPr', 'w:tblStylePr'];
const LATER: Readonly<Record<string, readonly string[]>> = { 'w:pPr': ['w:rPr', ...TABLE_LOOK], 'w:rPr': TABLE_LOOK };

/** Styles that hold code, by the names that Word, Pandoc and ASTra give them. */
const CODE_STYLES: ReadonlySet<string> = new Set(['Code', 'CodeChar', 'CodeBlock', 'SourceCode', 'VerbatimChar', 'HTMLCode', 'HTMLPreformatted']);

const childrenOf = (parent: Element, tag: string): Element | undefined =>
  Array.from(parent.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).tagName === tag);

function child(parent: Element, tag: string, first = false): Element {
  const found = childrenOf(parent, tag);
  if (found) return found;
  const el = createWordElement(parent.ownerDocument as Document, tag);
  // In a style the paragraph properties come before the run properties, and both before the table properties.
  const later = first ? parent.firstChild : (Array.from(parent.childNodes).find((n) => n.nodeType === 1 && (LATER[tag] ?? []).includes((n as Element).tagName)) ?? null);
  parent.insertBefore(el, later);
  return el;
}

/** Sets attributes of a child element and says whether that changed anything. */
function setOn(parent: Element, tag: string, attrs: Record<string, string>, drop: readonly string[] = []): boolean {
  const el = child(parent, tag);
  let changed = false;
  for (const [name, value] of Object.entries(attrs)) {
    if (el.getAttribute(name) !== value) {
      el.setAttribute(name, value);
      changed = true;
    }
  }
  for (const name of drop) {
    if (el.hasAttribute(name)) {
      el.removeAttribute(name);
      changed = true;
    }
  }
  return changed;
}

/** A theme attribute wins over a font name in Word, so it goes when a font is named. The East Asian font stays: a Latin font has no such letters. */
const setFont = (rPr: Element, font: string): boolean =>
  setOn(rPr, 'w:rFonts', { 'w:ascii': font, 'w:hAnsi': font, 'w:cs': font }, ['w:asciiTheme', 'w:hAnsiTheme', 'w:cstheme']);

export interface GuideOnTemplate {
  /** What changed, such as `body text (font, size)` or `Heading 1 (colour)`. */
  changed: string[];
  /** Notes about colours that had to change to stay readable. */
  notes: string[];
}

export function applyGuideToTemplateStyles(stylesDom: Document | null | undefined, guide: StyleGuideConfig): GuideOnTemplate {
  const { look, notes } = templateLookOf(guide);
  if (!stylesDom || !look) return { changed: [], notes };
  const styles = Array.from(stylesDom.getElementsByTagName('w:style'));
  const idOf = (s: Element): string => s.getAttribute('w:styleId') ?? '';
  const normal = styles.find((s) => idOf(s) === 'Normal');
  const defaults = stylesDom.getElementsByTagName('w:docDefaults')[0] ?? child(stylesDom.documentElement, 'w:docDefaults', true);
  const defaultRPr = child(child(defaults, 'w:rPrDefault', true), 'w:rPr');
  const defaultPPr = child(child(defaults, 'w:pPrDefault'), 'w:pPr');
  const changed: string[] = [];

  // The font that the body text has now: a style that names it follows the guide, and a style with a font of its own keeps it.
  const fontsOf = (rPr: Element | undefined): Element | undefined => (rPr ? childrenOf(rPr, 'w:rFonts') : undefined);
  const normalRPrBefore = normal ? childrenOf(normal, 'w:rPr') : undefined;
  const oldFont = fontsOf(normalRPrBefore)?.getAttribute('w:ascii') || fontsOf(defaultRPr)?.getAttribute('w:ascii') || '';

  // The main colour of the file is the colour of its first heading level, when that is a colour of its own and not the colour of the text.
  const colourOf = (style: Element | undefined): string => {
    const rPr = style ? childrenOf(style, 'w:rPr') : undefined;
    return (rPr ? childrenOf(rPr, 'w:color')?.getAttribute('w:val') : undefined) ?? '';
  };
  const oldAccent = colourOf(styles.find((s) => idOf(s) === 'Heading1')).toUpperCase();
  const oldInk = colourOf(normal).toUpperCase();

  const body = new Set<string>();
  const bodyRPrs = [defaultRPr, ...(normal ? [child(normal, 'w:rPr')] : [])];
  for (const rPr of bodyRPrs) {
    if (look.bodyFont && setFont(rPr, look.bodyFont)) body.add('font');
    if (look.bodySize !== undefined) {
      const size = String(look.bodySize);
      const a = setOn(rPr, 'w:sz', { 'w:val': size });
      const b = setOn(rPr, 'w:szCs', { 'w:val': size });
      if (a || b) body.add('size');
    }
    if (look.colors?.ink && setOn(rPr, 'w:color', { 'w:val': look.colors.ink }, ['w:themeColor', 'w:themeShade', 'w:themeTint'])) body.add('colour');
    sortChildrenBySchema(rPr, RPR_CHILD_ORDER);
  }
  for (const pPr of [defaultPPr, ...(normal ? [child(normal, 'w:pPr')] : [])]) {
    if (look.line !== undefined && setOn(pPr, 'w:spacing', { 'w:line': String(look.line), 'w:lineRule': 'auto' })) body.add('line spacing');
    if (look.widowControl !== undefined) {
      const had = childrenOf(pPr, 'w:widowControl');
      const off = had?.getAttribute('w:val') === '0';
      if (!had || off === look.widowControl) body.add('widow control');
      const el = child(pPr, 'w:widowControl');
      if (look.widowControl) el.removeAttribute('w:val');
      else el.setAttribute('w:val', '0');
    }
    sortChildrenBySchema(pPr, PPR_CHILD_ORDER);
  }
  if (look.bodyFont) {
    for (const style of styles) {
      const rPr = childrenOf(style, 'w:rPr');
      const fonts = fontsOf(rPr);
      if (!rPr || !fonts || style === normal || CODE_STYLES.has(idOf(style))) continue;
      const named = fonts.getAttribute('w:ascii');
      if ((oldFont && named === oldFont) || /^minor/.test(fonts.getAttribute('w:asciiTheme') ?? '')) {
        if (setFont(rPr, look.bodyFont)) body.add('font');
      }
    }
  }
  if (body.size > 0) changed.push(`body text (${Array.from(body).join(', ')})`);

  changed.push(...applyGuideHeadingStyles(stylesDom, guide, { atCreation: true }));

  // Where other styles draw in the main colour of the file (a quote, a callout, the lines of a table), they take the Primary of the guide.
  const accent = look.colors?.accent;
  if (accent && /^[0-9A-F]{6}$/.test(oldAccent) && oldAccent !== '000000' && oldAccent !== oldInk && oldAccent !== accent) {
    const recoloured: string[] = [];
    for (const style of styles) {
      let did = false;
      for (const el of Array.from(style.getElementsByTagName('*'))) {
        // The colour of text is `w:color w:val`; the colour of a line is the `w:color` attribute of a border.
        for (const name of el.tagName === 'w:color' ? ['w:val', 'w:color'] : ['w:color']) {
          if (el.getAttribute(name)?.toUpperCase() !== oldAccent) continue;
          el.setAttribute(name, accent);
          did = true;
        }
      }
      if (did) recoloured.push(idOf(style));
    }
    if (recoloured.length > 0) changed.push(`the main colour in ${recoloured.join(', ')}`);
  }

  for (const style of styles) {
    const id = idOf(style);
    const isCode = CODE_STYLES.has(id);
    const link = id === 'Hyperlink' ? (look.colors?.link ?? look.colors?.accent) : undefined;
    if (!(isCode && look.codeFont) && !link) continue;
    const rPr = child(style, 'w:rPr');
    const did = isCode ? setFont(rPr, look.codeFont as string) : setOn(rPr, 'w:color', { 'w:val': link as string }, ['w:themeColor', 'w:themeShade', 'w:themeTint']);
    sortChildrenBySchema(rPr, RPR_CHILD_ORDER);
    if (did) changed.push(isCode ? `${id} (font)` : 'links (colour)');
  }
  return { changed, notes };
}
