/**
 * The heading look of a style guide, written into the styles of the document.
 *
 * `typography.heading1` to `heading3` and `title` give a colour, size and weight, and `typography.headingFont` (else `fontFamily`, when the guide sets one;
 * for the title, the font of `title` first) the font. They go into the Heading 1 to 3 and Title paragraph styles, so every heading of that level, new or old, follows the guide and a person who
 * edits the document in Word sees the same styles. A style the document does not define is left alone.
 */
import type { StyleGuideConfig } from './types';
import { readableOnWhite } from './template-look';
import { createWordElement } from '../ooxml/ns';
import { RPR_CHILD_ORDER, sortChildrenBySchema } from '../ooxml/schema-order';

const hasHeadingStyle = (text: string): boolean => /heading\s?[123]\b|"title"/i.test(text);

/** True when an operation names a Heading 1 to 3 or Title style, so the guide's look for them is due. */
export function mentionsGuidedHeading(op: unknown): boolean {
  try {
    return hasHeadingStyle(JSON.stringify(op));
  } catch {
    return false;
  }
}

function child(parent: Element, tag: string): Element {
  const found = Array.from(parent.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).tagName === tag);
  if (found) return found;
  const el = createWordElement(parent.ownerDocument as Document, tag);
  parent.appendChild(el);
  return el;
}

const TARGETS = [
  { id: 'Title', name: 'Title', key: 'title', palette: 'primary' },
  { id: 'Heading1', name: 'Heading 1', key: 'heading1', palette: 'primary' },
  { id: 'Heading2', name: 'Heading 2', key: 'heading2', palette: 'secondary' },
  { id: 'Heading3', name: 'Heading 3', key: 'heading3', palette: undefined },
] as const;

/**
 * Writes the colours, sizes, weights and font of the guide into Title and Heading 1 to 3. Returns what changed, one entry per style such as
 * `Heading 1 (colour, font)`; an empty list means that the styles already had the guide's look.
 */
export function applyGuideHeadingStyles(
  stylesDom: Document | null | undefined,
  guide: StyleGuideConfig | undefined,
  options: { atCreation?: boolean } = {}
): string[] {
  if (!stylesDom || !guide) return [];
  const report: string[] = [];
  const styles = Array.from(stylesDom.getElementsByTagName('w:style'));
  const explicit = guide.explicit;
  // The heading font, else the body font: one font for the document. Only a font that the guide text sets is written.
  const headingFont = explicit?.includes('typography.headingfont')
    ? guide.typography?.headingFont
    : explicit?.includes('typography.fontfamily')
      ? guide.typography?.fontFamily
      : undefined;
  for (const target of TARGETS) {
    const look = guide.typography?.[target.key];
    // When an operation adds a heading, the title of a document is only restyled by the key that names it: a heading must not change the title.
    if (target.key === 'title' && !look && !options.atCreation) continue;
    const font = (target.key === 'title' ? guide.typography?.title?.font : undefined) ?? headingFont;
    const fromPalette = target.palette !== undefined && explicit?.includes(`palette.${target.palette}`) ? guide.palette[target.palette] : undefined;
    if (!look && !font && !fromPalette) continue;
    const style = styles.find((s) => s.getAttribute('w:styleId') === target.id && s.getAttribute('w:type') === 'paragraph');
    if (!style) continue;
    const rPr = child(style as Element, 'w:rPr');
    const parts = new Set<string>();
    const named: Record<string, string> = { 'w:color': 'colour', 'w:rFonts': 'font', 'w:sz': 'size' };
    const set = (tag: string, attrs: Record<string, string>): void => {
      const el = child(rPr, tag);
      for (const [k, v] of Object.entries(attrs)) if (el.getAttribute(k) !== v) { el.setAttribute(k, v); if (named[tag]) parts.add(named[tag]); }
    };
    // The colour the guide names, else Primary (Title, Heading 1) or Secondary (Heading 2) when the guide sets one, made readable on white.
    const color = look?.color ? readableOnWhite(look.color) : fromPalette ? readableOnWhite(fromPalette) : undefined;
    if (color) set('w:color', { 'w:val': color });
    if (look?.sizePt !== undefined) {
      const half = String(Math.round(look.sizePt * 2));
      set('w:sz', { 'w:val': half });
      set('w:szCs', { 'w:val': half });
    }
    if (look && look.bold !== undefined) {
      const b = child(rPr, 'w:b');
      if (look.bold) {
        if (b.hasAttribute('w:val')) { b.removeAttribute('w:val'); parts.add('weight'); }
      } else if (b.getAttribute('w:val') !== '0') { b.setAttribute('w:val', '0'); parts.add('weight'); }
    }
    if (font) {
      set('w:rFonts', { 'w:ascii': font, 'w:hAnsi': font, 'w:cs': font });
      // A theme font attribute wins over the name in Word, so it goes when a font is named.
      const fonts = child(rPr, 'w:rFonts');
      for (const theme of ['w:asciiTheme', 'w:hAnsiTheme', 'w:cstheme']) {
        if (fonts.hasAttribute(theme)) { fonts.removeAttribute(theme); parts.add('font'); }
      }
    }
    sortChildrenBySchema(rPr, RPR_CHILD_ORDER);
    if (parts.size > 0) report.push(`${target.name} (${Array.from(parts).sort().join(', ')})`);
  }
  return report;
}
