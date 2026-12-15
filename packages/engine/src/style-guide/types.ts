/**
 * The colours of a style guide: the main colour, optional secondary and accent colours, dark and light neutrals, and the colours for chart series, in order.
 */
export interface StyleGuidePalette {
  primary: string; // 6-char uppercase hex, no leading `#` (e.g. `1E3A8A`)
  secondary?: string;
  accent?: string;
  neutralDark?: string;
  neutralLight?: string;
  chartPalette: string[]; // at least 4 hex colors, series order
  /** The colour of links. Without it links take `primary`. */
  link?: string;
}

/**
 * The table settings of a style guide: header fill and text, alternating row fill, borders, whether rows stay together, and the space after a table.
 */
export interface StyleGuideTables {
  headerFill?: string;
  headerText?: string; // contrast text color for header cells
  headerBold?: boolean; // bold header row text (default true)
  alternatingFill?: string; // zebra-striping fill
  borderColor?: string;
  keepTogether?: boolean; // cantSplit rows + tblHeader/keepNext header
  /** Space before the first block a compose call creates after a table, in points (0 to 72; built-in 12). */
  spaceAfterPt?: number;
}

/**
 * The chart defaults of a style guide: sizes in inches, text sizes in points, the gridline colour and the font. A key that is missing means that the built-in default applies.
 */
export interface StyleGuideCharts {
  widthIn?: number;
  heightIn?: number;
  width3dIn?: number;
  height3dIn?: number;
  gridlineColor?: string; // 6-char uppercase hex
  fontFamily?: string;
  fontSizePt?: number;
  titleSizePt?: number;
}

/**
 * The type settings of a style guide: the font, the code font, and the look of the first two heading levels. The code font is drawn: composed code (fenced blocks and inline code) takes it. The others are checked and not drawn.
 */
export interface StyleGuideTypography {
  /** The body font. Also the font of the headings and the title when `headingFont` is not set, so a document uses one font. */
  fontFamily?: string;
  /** The font of the title and of every heading. */
  headingFont?: string;
  codeFont?: string;
  heading1?: StyleGuideHeading;
  heading2?: StyleGuideHeading;
  heading3?: StyleGuideHeading;
  /** The title of the document: its colour, font and size. A key that is missing follows the headings. */
  title?: StyleGuideTitle;
  /** The size of body text in points (7 to 18). The heading and title sizes scale with it unless the guide sets them. */
  bodySizePt?: number;
  /** The spacing of running text as a multiple of single spacing (1 to 3). */
  lineSpacing?: number;
}

/**
 * The look of a heading in a style guide: its colour, size, and whether it is bold. Only what the guide names is set.
 */
export interface StyleGuideHeading {
  color?: string; // 6-char uppercase hex, no leading `#` (e.g. `1E3A8A`)
  bold?: boolean;
  sizePt?: number;
}

/**
 * The look of the title in a style guide. Only what the guide names is set.
 */
export interface StyleGuideTitle extends StyleGuideHeading {
  font?: string;
}

export const STYLE_GUIDE_CALLOUT_THEMES = [
  'indigo',
  'emerald',
  'amber',
  'slate',
  'rose',
] as const;

/**
 * A callout colour theme.
 */
export type StyleGuideCalloutTheme =
  (typeof STYLE_GUIDE_CALLOUT_THEMES)[number];

/**
 * An alert tag that Markdown can use, as in `> [!NOTE]`.
 */
export type StyleGuideCalloutTag =
  'note' | 'tip' | 'important' | 'warning' | 'caution';

/**
 * The callout settings of a style guide: the default theme, a theme for each alert tag, and the space after a callout.
 */
export interface StyleGuideCallouts {
  defaultTheme?: StyleGuideCalloutTheme;
  tagThemes?: Partial<Record<StyleGuideCalloutTag, StyleGuideCalloutTheme>>;
  /** Space before the first block a compose call creates after a callout, in points (0 to 72; built-in 8). */
  spaceAfterPt?: number;
}

/**
 * The code block settings of a style guide: the background and the border colour.
 */
export interface StyleGuideCodeBlocks {
  background?: string;
  borderColor?: string;
}

export const STYLE_GUIDE_MARGINS = ['standard', 'narrow', 'wide'] as const;

/**
 * A margin size that a style guide can ask for.
 */
export type StyleGuideMargin = (typeof STYLE_GUIDE_MARGINS)[number];

/** The text of a header or footer, by position. A value may hold `{title}`, `{page}`, `{pages}` and `{date}`. */
export interface StyleGuideHeaderFooter {
  left?: string;
  center?: string;
  right?: string;
}

/**
 * The brand of a style guide: the logo of the company. `logo` is the name of an image file in the folder of the guide. When the guide is read from a
 * file, `logoData` holds the bytes of that file (base64), so a template takes the logo without reading a file again.
 */
export interface StyleGuideBrand {
  logo?: string;
  /** True also puts the logo in the header of the pages. */
  logoInHeader?: boolean;
  logoData?: string;
}

/**
 * The layout settings of a style guide: the page margin, and the control of lonely headings and widow lines.
 */
export interface StyleGuideLayout {
  /** The page margin on every side: `standard` (the template's own), `narrow` (0.5 in), `wide` (1 in above and below, 2 in at the sides) or a length such as `0.75in` or `2cm`. */
  margin?: StyleGuideMargin | string;
  preventOrphanHeadings?: boolean;
  widowControl?: boolean;
  /** The paper of a new document, such as `A4` or `Letter`. A page size that the caller gives wins. */
  pageSize?: string;
}

/**
 * A style guide after it has been read: its name, a palette and settings for tables, charts, typography, callouts, code blocks and layout.
 */
export interface StyleGuideConfig {
  name: string;
  version: 1; // guide format version — parser warns (never throws) on unknown
  description?: string;
  palette: StyleGuidePalette;
  tables: StyleGuideTables;
  /** Optional: absent when the guide has no Charts section. */
  charts?: StyleGuideCharts;
  typography: StyleGuideTypography;
  callouts: StyleGuideCallouts;
  codeBlocks: StyleGuideCodeBlocks;
  layout: StyleGuideLayout;
  /** Optional: absent when the guide has no Brand section. */
  brand?: StyleGuideBrand;
  /** Optional: absent when the guide has no Header section. A section that is there writes the whole header. */
  header?: StyleGuideHeaderFooter;
  /** Optional: absent when the guide has no Footer section. A section that is there writes the whole footer. */
  footer?: StyleGuideHeaderFooter;
  /**
   * The keys that the guide text sets, as `section.key` in lower case without spaces (`typography.fontfamily`). A key that is not listed
   * took the built-in default, and a document keeps its own look for it. Absent on the built-in default guide, which sets nothing.
   */
  explicit?: string[];
}

/**
 * One note from reading a style guide. A note about a value names its line, counted from 1.
 */
export type StyleGuideWarning = string;

/**
 * What `parseStyleGuide` returns: the `config`, and `warnings` for what it could not use.
 */
export interface StyleGuideParseResult {
  config: StyleGuideConfig;
  warnings: StyleGuideWarning[];
  /** The sections the guide leaves out, which the built-in defaults fill. This is normal, so it is not a warning. */
  defaultsUsed: string[];
}
