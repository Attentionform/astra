/**
 * The heading look of a style guide, written into the styles of the document.
 *
 * `typography.heading1` and `heading2` give a colour and a weight, and `typography.headingFont` (else `fontFamily`, when the guide sets one) the font. They go into the
 * Heading 1 and Heading 2 paragraph styles, so every heading of that level, new or old, follows the guide and a person who
 * edits the document in Word sees the same styles. A style the document does not define is left alone.
 */
import type { StyleGuideConfig } from './types';
import { readableOnWhite } from './template-look';
import { createWordElement } from '../ooxml/ns';
import { RPR_CHILD_ORDER, sortChildrenBySchema } from '../ooxml/schema-order';

const hasHeadingStyle = (text: string): boolean => /heading\s?[12]\b/i.test(text);

/** True when an operation names a Heading 1 or Heading 2 style, so the guide's heading look is due. */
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

/**
 * Writes the heading colours, weights and the font of the guide into Heading1 and Heading2. Returns what changed, one entry per style such as
 * `Heading 1 (colour, font)`; an empty list means that the styles already had the guide's look.
 */
export function applyGuideHeadingStyles(stylesDom: Document | null | undefined, guide: StyleGuideConfig | undefined): string[] {
  if (!stylesDom || !guide) return [];
  const report: string[] = [];
  const styles = Array.from(stylesDom.getElementsByTagName('w:style'));
  for (const level of [1, 2] as const) {
    const look = guide.typography?.[`heading${level}` as 'heading1' | 'heading2'];
    // The heading font, else the body font: one font for the document. Only a font that the guide text sets is written.
    const explicit = guide.explicit;
    const font = explicit?.includes('typography.headingfont')
      ? guide.typography?.headingFont
      : explicit?.includes('typography.fontfamily')
        ? guide.typography?.fontFamily
        : undefined;
    if (!look && !font && !(explicit?.includes(level === 1 ? 'palette.primary' : 'palette.secondary'))) continue;
    const style = styles.find((s) => s.getAttribute('w:styleId') === `Heading${level}` && s.getAttribute('w:type') === 'paragraph');
    if (!style) continue;
    const rPr = child(style as Element, 'w:rPr');
    const parts = new Set<string>();
    const named: Record<string, string> = { 'w:color': 'colour', 'w:rFonts': 'font' };
    const set = (tag: string, attrs: Record<string, string>): void => {
      const el = child(rPr, tag);
      for (const [k, v] of Object.entries(attrs)) if (el.getAttribute(k) !== v) { el.setAttribute(k, v); if (named[tag]) parts.add(named[tag]); }
    };
    // The colour the guide names for the heading, else Primary (Heading 1) or Secondary (Heading 2) when the guide sets one, made readable on white.
    const accent = level === 1 ? 'palette.primary' : 'palette.secondary';
    const fromPalette = explicit?.includes(accent) ? (level === 1 ? guide.palette.primary : guide.palette.secondary) : undefined;
    const color = look?.color ?? (fromPalette ? readableOnWhite(fromPalette) : undefined);
    if (color) set('w:color', { 'w:val': color });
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
    if (parts.size > 0) report.push(`Heading ${level} (${Array.from(parts).sort().join(', ')})`);
  }
  return report;
}
