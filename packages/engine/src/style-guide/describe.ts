/**
 * Looking at style guides: which ones ship with ASTra, what a guide sets and what each key changes, and a starter guide to write your own.
 * One table of keys feeds both the description and the starter, so neither can list a key that the other does not know.
 */
import { isFileGuideRef } from './parser';
import { listBundledGuides, resolveStyleGuide, type ResolveStyleGuideOptions } from './resolve';
import type { StyleGuideConfig, StyleGuideHeading } from './types';

interface GuideKey {
  section: 'Palette' | 'Typography' | 'Tables' | 'Charts' | 'Callouts' | 'Code Blocks' | 'Layout' | 'Brand' | 'Header' | 'Footer';
  key: string;
  /** The value in a parsed guide, written the way a guide writes it. */
  read: (config: StyleGuideConfig) => string | undefined;
  /** What the key changes. */
  does: string;
  /** A value for the starter guide. */
  example: string;
  /** The key also decides the look of composed tables, callouts and code blocks when the guide leaves it out. */
  composed?: boolean;
}

const colour = (hex: string | undefined): string | undefined => (hex === undefined ? undefined : `#${hex}`);
const flag = (value: boolean | undefined): string | undefined => (value === undefined ? undefined : String(value));
const unit = (value: number | undefined, suffix: string): string | undefined => (value === undefined ? undefined : `${value}${suffix}`);
const look = (value: (StyleGuideHeading & { font?: string }) | undefined): string | undefined => {
  if (value === undefined) return undefined;
  const parts = [colour(value.color), value.bold === undefined ? undefined : value.bold ? 'bold' : 'not bold', unit(value.sizePt, 'pt'), value.font];
  return parts.filter((part) => part !== undefined).join(', ');
};
const heading = (level: 1 | 2 | 3, color: string): GuideKey => ({
  section: 'Typography',
  key: `Heading ${level}`,
  read: (c) => look(c.typography[`heading${level}`]),
  does: `The colour, weight and size of Heading ${level}. Only what you name changes.`,
  example: `${color}, bold`,
});
const calloutTag = (tag: 'note' | 'tip' | 'important' | 'warning' | 'caution', example: string): GuideKey => ({
  section: 'Callouts',
  key: `${tag[0].toUpperCase()}${tag.slice(1)} Theme`,
  read: (c) => c.callouts.tagThemes?.[tag],
  does: `The colour theme of "> [!${tag.toUpperCase()}]" alerts.`,
  example,
});
const running = (section: 'Header' | 'Footer', key: 'Left' | 'Center' | 'Right', example: string): GuideKey => ({
  section,
  key,
  read: (c) => (section === 'Header' ? c.header : c.footer)?.[key.toLowerCase() as 'left' | 'center' | 'right'],
  does: `The ${key.toLowerCase()} of the ${section.toLowerCase()} on the pages after a cover. {title}, {page}, {pages} and {date} become fields.`,
  example,
});

const GUIDE_KEY_TABLE: readonly GuideKey[] = [
  { section: 'Palette', key: 'Primary', read: (c) => colour(c.palette.primary), does: 'The accent: cover rule, title, Heading 1, links and table header fill.', example: '#1E3A8A' },
  { section: 'Palette', key: 'Secondary', read: (c) => colour(c.palette.secondary), does: 'Heading 2.', example: '#0369A1' },
  { section: 'Palette', key: 'Accent', read: (c) => colour(c.palette.accent), does: 'The Callout style of the template.', example: '#D97706' },
  { section: 'Palette', key: 'Neutral Dark', read: (c) => colour(c.palette.neutralDark), does: 'The body text.', example: '#1E293B' },
  { section: 'Palette', key: 'Neutral Light', read: (c) => colour(c.palette.neutralLight), does: 'The fill of code and of banded table rows.', example: '#F8FAFC' },
  { section: 'Palette', key: 'Link', read: (c) => colour(c.palette.link), does: 'The colour of links; without it they take Primary.', example: '#2563EB' },
  { section: 'Palette', key: 'Chart Palette', read: (c) => c.palette.chartPalette.map((hex) => `#${hex}`).join(', '), does: 'The colours of chart series, in order (at least four).', example: '#1E3A8A, #0284C7, #10B981, #F59E0B', composed: true },
  { section: 'Typography', key: 'Font Family', read: (c) => c.typography.fontFamily, does: 'The body font, and the heading font unless Heading Font is set.', example: 'Calibri' },
  { section: 'Typography', key: 'Heading Font', read: (c) => c.typography.headingFont, does: 'The font of the title and of every heading.', example: 'Cambria' },
  { section: 'Typography', key: 'Code Font', read: (c) => c.typography.codeFont, does: 'The font of code blocks and inline code.', example: 'Consolas', composed: true },
  { section: 'Typography', key: 'Body Size', read: (c) => unit(c.typography.bodySizePt, 'pt'), does: 'The size of body text, 7 to 18 points; heading sizes scale with it.', example: '11pt' },
  { section: 'Typography', key: 'Line Spacing', read: (c) => unit(c.typography.lineSpacing, ''), does: 'The spacing of running text, as a multiple of single spacing (1 to 3).', example: '1.15' },
  { section: 'Typography', key: 'Title', read: (c) => look(c.typography.title), does: 'The colour, weight, size and font of the title.', example: '#1E3A8A, bold, 28pt' },
  heading(1, '#1E3A8A'),
  heading(2, '#0369A1'),
  heading(3, '#1E293B'),
  { section: 'Tables', key: 'Header Fill', read: (c) => colour(c.tables.headerFill), does: 'The fill of table header rows.', example: '#1E3A8A', composed: true },
  { section: 'Tables', key: 'Header Text', read: (c) => colour(c.tables.headerText), does: 'The text colour of table header rows.', example: '#FFFFFF', composed: true },
  { section: 'Tables', key: 'Header Bold', read: (c) => flag(c.tables.headerBold), does: 'Whether table header text is bold.', example: 'true', composed: true },
  { section: 'Tables', key: 'Alternating Fill', read: (c) => colour(c.tables.alternatingFill), does: 'The fill of every second data row.', example: '#F8FAFC', composed: true },
  { section: 'Tables', key: 'Border Color', read: (c) => colour(c.tables.borderColor), does: 'The colour of table borders.', example: '#CBD5E1', composed: true },
  { section: 'Tables', key: 'Keep Together', read: (c) => flag(c.tables.keepTogether), does: 'Rows do not split over pages and the header row repeats.', example: 'true', composed: true },
  { section: 'Tables', key: 'Space After', read: (c) => unit(c.tables.spaceAfterPt, 'pt'), does: 'The space before what follows a composed table (0 to 72 points; 12 without it).', example: '12pt' },
  { section: 'Charts', key: 'Width', read: (c) => unit(c.charts?.widthIn, 'in'), does: 'The width of a new chart.', example: '6in' },
  { section: 'Charts', key: 'Height', read: (c) => unit(c.charts?.heightIn, 'in'), does: 'The height of a new chart.', example: '3.5in' },
  { section: 'Charts', key: '3D Width', read: (c) => unit(c.charts?.width3dIn, 'in'), does: 'The width of a new 3D chart.', example: '6in' },
  { section: 'Charts', key: '3D Height', read: (c) => unit(c.charts?.height3dIn, 'in'), does: 'The height of a new 3D chart.', example: '4in' },
  { section: 'Charts', key: 'Gridline Color', read: (c) => colour(c.charts?.gridlineColor), does: 'The colour of chart gridlines.', example: '#E2E8F0' },
  { section: 'Charts', key: 'Font Family', read: (c) => c.charts?.fontFamily, does: 'The font of chart text.', example: 'Calibri' },
  { section: 'Charts', key: 'Font Size', read: (c) => unit(c.charts?.fontSizePt, 'pt'), does: 'The size of chart labels.', example: '9pt' },
  { section: 'Charts', key: 'Title Size', read: (c) => unit(c.charts?.titleSizePt, 'pt'), does: 'The size of chart titles.', example: '12pt' },
  { section: 'Callouts', key: 'Default Theme', read: (c) => c.callouts.defaultTheme, does: 'The colour theme of callouts: indigo, emerald, amber, slate or rose.', example: 'slate', composed: true },
  { section: 'Callouts', key: 'Space After', read: (c) => unit(c.callouts.spaceAfterPt, 'pt'), does: 'The space before what follows a composed callout (0 to 72 points; 8 without it).', example: '8pt' },
  calloutTag('note', 'indigo'),
  calloutTag('tip', 'emerald'),
  calloutTag('important', 'indigo'),
  calloutTag('warning', 'amber'),
  calloutTag('caution', 'rose'),
  { section: 'Code Blocks', key: 'Background', read: (c) => colour(c.codeBlocks.background), does: 'The fill of composed code blocks.', example: '#F1F5F9', composed: true },
  { section: 'Code Blocks', key: 'Border Color', read: (c) => colour(c.codeBlocks.borderColor), does: 'The border of composed code blocks.', example: '#CBD5E1', composed: true },
  { section: 'Layout', key: 'Page Size', read: (c) => c.layout.pageSize, does: 'The paper of a new document, such as A4 or Letter.', example: 'A4' },
  { section: 'Layout', key: 'Margin', read: (c) => c.layout.margin, does: 'The page margin: standard, narrow, wide, or a length from 0.25 to 3 inches.', example: 'standard' },
  { section: 'Layout', key: 'Prevent Orphan Headings', read: (c) => flag(c.layout.preventOrphanHeadings), does: 'A heading stays on the page of the text under it.', example: 'true', composed: true },
  { section: 'Layout', key: 'Widow Control', read: (c) => flag(c.layout.widowControl), does: 'No single line of a paragraph is left alone on a page.', example: 'true' },
  { section: 'Brand', key: 'Logo', read: (c) => c.brand?.logo, does: 'An image file in the folder of the guide: it replaces the sample logo of a new template.', example: 'logo.png' },
  { section: 'Brand', key: 'Logo In Header', read: (c) => flag(c.brand?.logoInHeader), does: 'True also puts the logo at the left of the header of the pages.', example: 'true' },
  running('Header', 'Left', '{title}'),
  running('Header', 'Center', 'Draft'),
  running('Header', 'Right', '{date}'),
  running('Footer', 'Left', 'Confidential'),
  running('Footer', 'Center', '{title}'),
  running('Footer', 'Right', 'Page {page} of {pages}'),
];

/** The mark that the parser leaves in `explicit` for a key that a guide sets. */
const markOf = (entry: GuideKey): string => {
  const section = entry.section === 'Code Blocks' ? 'codeblocks' : entry.section.toLowerCase();
  return `${section}.${entry.key.toLowerCase().replace(/\s+/g, '')}`;
};

export interface BundledStyleGuide {
  /** The name to give where a style guide is asked for. */
  name: string;
  /** One sentence about the look. */
  summary: string;
}

export interface StyleGuideSetting {
  section: string;
  key: string;
  /** What the guide sets. Absent when the guide leaves the key out, and the template keeps its own look. */
  value?: string;
  /** For a key that the guide leaves out: what composed tables, callouts, code blocks and charts take all the same. */
  applies?: string;
  /** What the key changes. */
  does: string;
}

export interface StyleGuideDescription {
  name: string;
  /** Where the guide was read from. */
  file: string;
  description?: string;
  /** Every key that a guide can set, in the order of the sections. */
  settings: StyleGuideSetting[];
  /** What could not be read in the guide. */
  warnings: string[];
}

const BUILT_IN_SUMMARY = 'What a document gets when it is given no guide: the template keeps its own look.';

const firstSentence = (text: string | undefined): string => {
  const plain = (text ?? '').replace(/<!--[\s\S]*?-->/g, '').replace(/\s+/g, ' ').trim();
  return /^.*?[.!?](?=\s|$)/.exec(plain)?.[0] ?? plain;
};

/** The style guides that ship with ASTra, each with one sentence about its look. */
export function listStyleGuides(): BundledStyleGuide[] {
  return listBundledGuides().map((name) => ({ name, summary: name === 'default' ? BUILT_IN_SUMMARY : firstSentence(resolveStyleGuide(name).config.description) }));
}

/** What a style guide, given by name or by path, sets, and what each key changes. */
export function describeStyleGuide(ref: string, options?: ResolveStyleGuideOptions): StyleGuideDescription {
  const resolved = resolveStyleGuide(ref, options);
  const { config } = resolved;
  const explicit = new Set(config.explicit ?? []);
  const settings = GUIDE_KEY_TABLE.map((entry): StyleGuideSetting => {
    const read = entry.read(config);
    const set = explicit.has(markOf(entry));
    return {
      section: entry.section,
      key: entry.key,
      ...(set && read !== undefined ? { value: read } : {}),
      ...(!set && entry.composed && read !== undefined ? { applies: read } : {}),
      does: entry.does,
    };
  });
  const builtIn = !isFileGuideRef(ref) && config.explicit === undefined;
  const description = config.description?.replace(/<!--[\s\S]*?-->/g, '').trim();
  return {
    name: builtIn ? 'default' : config.name,
    file: resolved.filePath,
    ...(builtIn ? { description: BUILT_IN_SUMMARY } : description ? { description } : {}),
    settings,
    warnings: [...resolved.warnings],
  };
}

/**
 * A style guide to start from, with every key that a guide can set. A few are set; the others wait in comments, each with what it changes, and
 * are turned on by taking away the comment marks.
 */
export function starterStyleGuide(name = 'My guide'): string {
  const set = new Set(['Palette.Primary', 'Palette.Secondary', 'Typography.Font Family', 'Typography.Heading Font']);
  const lines = [
    `# Style Guide: ${name}`,
    '',
    'Say in one sentence what this look is for.',
    '',
    '<!-- A key in a comment is off: the document keeps the look of its template. Take the comment marks away to turn it on. -->',
  ];
  let section = '';
  for (const entry of GUIDE_KEY_TABLE) {
    if (entry.section !== section) {
      section = entry.section;
      lines.push('', `## ${section}`);
    }
    const line = `- ${entry.key}: ${entry.example}`;
    lines.push(`<!-- ${entry.does.replace(/-->/g, '')} -->`, set.has(`${section}.${entry.key}`) ? line : `<!-- ${line} -->`);
  }
  return `${lines.join('\n')}\n`;
}
