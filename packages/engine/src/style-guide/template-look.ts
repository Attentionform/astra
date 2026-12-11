/**
 * What a style guide asks of a new built-in template. The template gives the structure (cover, sections, furniture) and the guide gives the
 * look. Only the keys that the guide text sets count: a key that the guide leaves out keeps the look of the template, and the built-in
 * default guide, which sets nothing, changes nothing.
 */
import type { StyleGuideConfig } from './types';
import type { TemplateLook } from '../templates/themes';
import { marginLengthTwips } from './parser';

const sets = (guide: StyleGuideConfig | undefined, key: string): boolean => guide?.explicit?.includes(key) === true;

/** The fonts and the widow control that the guide sets, or undefined when it sets none of them. */
export function templateLookOf(guide: StyleGuideConfig | undefined): TemplateLook | undefined {
  if (!guide) return undefined;
  const look: TemplateLook = {};
  const t = guide.typography;
  if (sets(guide, 'typography.fontfamily') && t.fontFamily) look.bodyFont = t.fontFamily;
  if (sets(guide, 'typography.headingfont') && t.headingFont) look.headingFont = t.headingFont;
  if (sets(guide, 'typography.codefont') && t.codeFont) look.codeFont = t.codeFont;
  if (sets(guide, 'layout.widowcontrol') && guide.layout.widowControl !== undefined) look.widowControl = guide.layout.widowControl;
  return Object.keys(look).length > 0 ? look : undefined;
}

/** Margins in twips for the `page.margins` option of a new document. */
export interface GuideMargins {
  top: number;
  bottom: number;
  left: number;
  right: number;
  header: number;
  footer: number;
}

/** The header and footer sit half a margin from the edge, and no further than the usual half inch, so they stay inside a small margin. */
const edgeDistance = (margin: number): number => Math.min(720, Math.floor(margin / 2));

/**
 * The margins of the guide as the `page.margins` option of a new document, or undefined when the guide sets none, or sets `standard`
 * (the margins of the template and its paper). `narrow` is 0.5 in all round; `wide` is 1 in above and below and 2 in at the sides; any other
 * value is a length for all four sides. The header and footer move in with a small margin, so they never sit on the text.
 */
export function pageMarginsOf(guide: StyleGuideConfig | undefined): GuideMargins | undefined {
  if (!guide || !sets(guide, 'layout.margin')) return undefined;
  const margin = guide.layout.margin?.trim().toLowerCase();
  if (!margin || margin === 'standard') return undefined;
  const sides = (top: number, left: number): GuideMargins => ({ top, bottom: top, left, right: left, header: edgeDistance(top), footer: edgeDistance(top) });
  if (margin === 'narrow') return sides(720, 720);
  if (margin === 'wide') return sides(1440, 2880);
  const twips = marginLengthTwips(margin);
  return twips === null ? undefined : sides(twips, twips);
}
