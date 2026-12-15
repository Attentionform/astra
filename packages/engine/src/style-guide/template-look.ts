/**
 * What a style guide asks of a new built-in template. The template gives the structure (cover, sections, furniture) and the guide gives the
 * look. Only the keys that the guide text sets count: a key that the guide leaves out keeps the look of the template, and the built-in
 * default guide, which sets nothing, changes nothing.
 */
import type { StyleGuideConfig } from './types';
import type { TemplateLook } from '../templates/themes';
import { contrast } from '../templates/design';
import { marginLengthTwips } from './parser';

const sets = (guide: StyleGuideConfig | undefined, key: string): boolean => guide?.explicit?.includes(key) === true;

/** Text on white must reach WCAG AA. */
const TEXT_ON_WHITE = 4.5;

const channels = (hex: string): [number, number, number] => [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16)) as [number, number, number];
const toHex = (c: number[]): string => c.map((v) => Math.max(0, Math.min(255, Math.round(v))).toString(16).padStart(2, '0')).join('').toUpperCase();

/** A colour mixed with white: `amount` 0 is the colour, 1 is white. */
export function tint(hex: string, amount: number): string {
  return toHex(channels(hex).map((v) => v + (255 - v) * amount));
}

/** One text colour on a background, made darker in small steps until it reaches `min`, and the note that says so when it had to be. */
function readable(name: string, hex: string, background: string, min: number, where: string): { color: string; note?: string } {
  const before = contrast(hex, background);
  if (before >= min) return { color: hex };
  let color = hex;
  for (let i = 0; i < 40 && contrast(color, background) < min; i++) color = toHex(channels(color).map((v) => v * 0.92));
  const white = background === 'FFFFFF' ? 'white' : `#${background}`;
  return {
    color,
    note: `${name} #${hex} has a contrast of ${before.toFixed(1)}:1 on ${white}, below ${min}:1 for text; ${where} use #${color} (${contrast(color, background).toFixed(1)}:1)`,
  };
}

/** A colour for text on white: the colour itself, or the darker colour that reaches 4.5:1. */
export function readableOnWhite(hex: string): string {
  return readable('', hex, 'FFFFFF', TEXT_ON_WHITE, '').color;
}

/** What a guide asks of a new template, and the notes about the colours that had to change to stay readable. */
export interface GuideLook {
  look: TemplateLook | undefined;
  notes: string[];
}

/**
 * The fonts, the widow control and the colours that the guide sets, or no look when it sets none of them.
 * `Primary` is the accent of the template (cover rule, title, Heading 1, links), `Secondary` the colour of Heading 2, `Neutral Dark` the
 * body text, `Neutral Light` the fill of code and banded rows, and `Accent` the callout. A colour that cannot be read on white is darkened
 * to 4.5:1 and the note names both colours and the ratio.
 */
export function templateLookOf(guide: StyleGuideConfig | undefined): GuideLook {
  if (!guide) return { look: undefined, notes: [] };
  const look: TemplateLook = {};
  const notes: string[] = [];
  const t = guide.typography;
  if (sets(guide, 'typography.fontfamily') && t.fontFamily) look.bodyFont = t.fontFamily;
  if (sets(guide, 'typography.headingfont') && t.headingFont) look.headingFont = t.headingFont;
  if (sets(guide, 'typography.codefont') && t.codeFont) look.codeFont = t.codeFont;
  if (sets(guide, 'layout.widowcontrol') && guide.layout.widowControl !== undefined) look.widowControl = guide.layout.widowControl;

  const colors: NonNullable<TemplateLook['colors']> = {};
  const p = guide.palette;
  const take = (name: string, hex: string | undefined, key: string, where: string): string | undefined => {
    if (!sets(guide, key) || !hex) return undefined;
    const r = readable(name, hex, 'FFFFFF', TEXT_ON_WHITE, where);
    if (r.note) notes.push(r.note);
    return r.color;
  };
  const primary = take('Primary', p.primary, 'palette.primary', 'the title, headings and links');
  if (primary) Object.assign(colors, { accent: primary, accentSoft: tint(primary, 0.9), title: primary });
  const secondary = take('Secondary', p.secondary, 'palette.secondary', 'Heading 2');
  if (secondary) colors.heading2 = secondary;
  const ink = take('Neutral Dark', p.neutralDark, 'palette.neutraldark', 'the body text');
  if (ink) colors.ink = ink;
  if (sets(guide, 'palette.accent') && p.accent) {
    colors.callout = p.accent;
    colors.calloutSoft = tint(p.accent, 0.9);
  }
  if (sets(guide, 'palette.neutrallight') && p.neutralLight) {
    const text = colors.ink ?? '1B2430';
    if (contrast(text, p.neutralLight) >= TEXT_ON_WHITE) colors.wash = p.neutralLight;
    else notes.push(`Neutral Light #${p.neutralLight} is too dark for the text #${text} (${contrast(text, p.neutralLight).toFixed(1)}:1, below ${TEXT_ON_WHITE}:1); the fill of code and banded rows keeps the colour of the template`);
  }
  // The keys that name one thing win over the palette.
  const named = (name: string, hex: string | undefined, key: 'title' | 'heading1' | 'heading2' | 'heading3', where: string): void => {
    if (!hex) return;
    const r = readable(name, hex, 'FFFFFF', TEXT_ON_WHITE, where);
    if (r.note) notes.push(r.note);
    colors[key] = r.color;
    if (key === 'title') colors.namedTitle = r.color;
  };
  named('Title', t.title?.color, 'title', 'the title');
  named('Heading 1', t.heading1?.color, 'heading1', 'Heading 1');
  named('Heading 2', t.heading2?.color, 'heading2', 'Heading 2');
  named('Heading 3', t.heading3?.color, 'heading3', 'Heading 3');
  if (p.link) {
    const r = readable('Link', p.link, 'FFFFFF', TEXT_ON_WHITE, 'links');
    if (r.note) notes.push(r.note);
    colors.link = r.color;
  }
  if (Object.keys(colors).length > 0) look.colors = colors;

  if (t.title?.font) look.titleFont = t.title.font;
  if (t.bodySizePt !== undefined) look.bodySize = Math.round(t.bodySizePt * 2);
  if (t.lineSpacing !== undefined) look.line = Math.round(t.lineSpacing * 240);
  const levels = [
    ['title', t.title],
    ['h1', t.heading1],
    ['h2', t.heading2],
    ['h3', t.heading3],
  ] as const;
  const sizes = Object.fromEntries(levels.flatMap(([key, set]) => (set?.sizePt === undefined ? [] : [[key, Math.round(set.sizePt * 2)]])));
  if (Object.keys(sizes).length > 0) look.sizes = sizes;
  const bold = Object.fromEntries(levels.flatMap(([key, set]) => (set?.bold === undefined ? [] : [[key, set.bold]])));
  if (Object.keys(bold).length > 0) look.bold = bold;
  if (sets(guide, 'brand.logo') && guide.brand?.logoData) {
    look.logo = guide.brand.logoData;
    if (guide.brand.logoInHeader === true) look.logoInHeader = true;
  }
  return { look: Object.keys(look).length > 0 ? look : undefined, notes };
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
