import type { Theme } from './design';

const sizes = { body: 22, title: 56, subtitle: 28, h1: 36, h2: 28, h3: 24, h4: 22, small: 18, code: 20 };

/** Calibri family, deep teal accent. Modern and neutral. */
export const TEAL: Theme = {
  name: 'Teal',
  fonts: { body: 'Calibri', heading: 'Calibri', mono: 'Consolas' },
  colors: { ink: '1F2933', muted: '5B6770', accent: '0B5C6B', accentSoft: 'E6F1F3', rule: 'C5CED3', wash: 'F3F5F6', placeholder: '6B7780' },
  sizes,
};

/** Cambria headings over Calibri body, navy accent. Formal. */
export const NAVY: Theme = {
  name: 'Navy',
  fonts: { body: 'Calibri', heading: 'Cambria', mono: 'Consolas' },
  colors: { ink: '1B2430', muted: '47515F', accent: '1F3A5F', accentSoft: 'E8EDF4', rule: 'C9D1DC', wash: 'F2F4F7', placeholder: '4C5664' },
  sizes,
};

/** Cambria body and headings, graphite with a warm brick accent. Editorial. */
export const BRICK: Theme = {
  name: 'Brick',
  fonts: { body: 'Cambria', heading: 'Calibri', mono: 'Consolas' },
  colors: { ink: '262626', muted: '5F5A55', accent: '9A3B26', accentSoft: 'F7ECE8', rule: 'D4CCC6', wash: 'F5F2EF', placeholder: '6F6963' },
  sizes: { ...sizes, body: 22 },
};

export const CANDIDATES: Theme[] = [TEAL, NAVY, BRICK];

/** The design direction chosen in T0 (2026-11-20): Navy. Cambria headings over Calibri body read as formal and neutral, both ship with Word and have metric-compatible fallbacks (Caladea, Carlito) in LibreOffice. */
export const DESIGN: Theme = NAVY;
export const DESIGN_VERSION = 1;

/** The templates whose design changed since version 1. A document made from an older design is appended to, not recognised. */
const REDESIGNED: Readonly<Record<string, number>> = { invoice: 2, letter: 2, memo: 2, newsletter: 2, novel: 2, proposal: 2, report: 2, 'research-paper': 2, 'research-paper-two-column': 2, 'technical-spec': 2 };

/** The design version that a document made from this template records. */
export const designVersionFor = (template: string): number => REDESIGNED[template] ?? DESIGN_VERSION;

/** Standard manuscript format: Times New Roman 12 pt, double spaced, black on white. */
export const MANUSCRIPT: Theme = {
  name: 'Manuscript',
  variant: 'manuscript',
  fonts: { body: 'Times New Roman', heading: 'Times New Roman', mono: 'Courier New' },
  colors: { ink: '111111', muted: '444444', accent: '111111', accentSoft: 'F2F2F2', rule: 'BBBBBB', wash: 'F5F5F5', placeholder: '595959' },
  sizes: { body: 24, title: 28, subtitle: 24, h1: 24, h2: 24, h3: 24, h4: 24, small: 20, code: 22 },
};

/**
 * What a style guide changes in a built-in template: only the keys the guide sets. A key that is missing keeps the look of the template.
 * The template gives the structure (cover, sections, furniture) and the guide gives the fonts, as one pair: the body font and the heading font.
 */
export interface TemplateLook {
  /** The body font. Also the heading font when `headingFont` is not set. */
  bodyFont?: string;
  /** The font of the title and of every heading. */
  headingFont?: string;
  codeFont?: string;
  /** False turns widow and orphan control off. */
  widowControl?: boolean;
  /** Colours that replace those of the template, already checked for contrast. A colour that is missing keeps the colour of the template. */
  colors?: Partial<Theme['colors']>;
  /** The size of body text in half-points: every other size scales with it. */
  bodySize?: number;
  /** Sizes in half-points that win over the scale. */
  sizes?: Partial<Pick<Theme['sizes'], 'title' | 'h1' | 'h2' | 'h3'>>;
  line?: number;
  titleFont?: string;
  bold?: Theme['bold'];
  /** The logo of the guide as base64: it replaces the sample logo of the template. */
  logo?: string;
  /** The logo also goes in the header of the pages. */
  logoInHeader?: boolean;
}

/** Every size of a theme scaled to a body size, to the nearest half-point, then the sizes that are set by name. */
function sized(sizes: Theme['sizes'], look: TemplateLook): Theme['sizes'] {
  const factor = look.bodySize === undefined ? 1 : look.bodySize / sizes.body;
  const scaled = Object.fromEntries(Object.entries(sizes).map(([key, value]) => [key, Math.round(value * factor)])) as Theme['sizes'];
  return { ...scaled, ...look.sizes };
}

/** A theme with the look of a guide applied. Without a look the theme is returned as it is. */
export function themed(base: Theme, look?: TemplateLook): Theme {
  if (!look) return base;
  const body = look.bodyFont ?? base.fonts.body;
  // One font pair: a body font alone also goes to the headings, so a document never mixes three fonts.
  const heading = look.headingFont ?? look.bodyFont ?? base.fonts.heading;
  return {
    ...base,
    fonts: { body, heading, mono: look.codeFont ?? base.fonts.mono },
    ...(look.widowControl !== undefined ? { widowControl: look.widowControl } : {}),
    ...(look.colors ? { colors: { ...base.colors, ...look.colors } } : {}),
    ...(look.bodySize !== undefined || look.sizes ? { sizes: sized(base.sizes, look) } : {}),
    ...(look.line !== undefined ? { line: look.line } : {}),
    ...(look.titleFont !== undefined ? { titleFont: look.titleFont } : {}),
    ...(look.bold ? { bold: look.bold } : {}),
  };
}
