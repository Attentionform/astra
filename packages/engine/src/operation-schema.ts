import { z } from 'zod';
import { namingReplacements, REPLACED_PAGE_SETUP_FIELDS } from './removed-fields';
import { BORDER_LINES, BORDER_SPACE_MAX, BORDER_WIDTH_MAX, BORDER_WIDTH_MIN, colourDescription, colourForms, colourPattern, HIGHLIGHT_COLOURS, type ColourOptions } from './operations/colour';
import { toError } from './errors';
import { anchorAliasOf } from './anchor-alias';
import { describeTableSubOpKeys, unknownParamsError } from './operation-params';
import { SUPPORTED_CHART_2D_AND_3D_TYPES } from './chart-types';

/**
 * Track-B strict operation schema defense.
 * Kills `z.record(z.any())`: every operation is a member of a
 * `z.discriminatedUnion('action', [...])` with per-action required fields.
 * Unknown actions, missing required fields, and unknown flat keys are
 * rejected at the schema gate (with remedy) instead of wasting agent steps
 * on engine errors. No `any` anywhere — unknown payloads use `z.unknown()`.
 *
 * Second gate stays in the engine (loud errors with hints for bad ids,
 * out-of-bounds indexes, unknown table sub-ops). `params` nesting (OP-16)
 * is accepted as a string-keyed record of unknowns where the engine
 * supports it; deep nested-value validation is the engine's job.
 */

const nodeId = z.string().min(1).max(256);
const nodeIdOrList = z.union([nodeId, z.array(nodeId).min(1).max(100)]);
const expectedVersion = z.number().int().nonnegative().describe('The version of the node that the caller read; the edit is refused when the node has changed since.').optional();
const nestedParams = z.record(z.string(), z.unknown()).optional();
const sectionNumber = z.number().int().positive('sections count from 1 (1 is the first section)').describe('Section number, counting from 1 (1 is the first section).');
const position = z.enum(['before', 'after']);
const ANCHOR_REF_DESCRIPTION =
  "A node id from inspect_document, or 'start' / 'end' for the first / last block of the document (no inspect needed; '@start' and '@end' work too). With 'start', position defaults to 'before'; with 'end', to 'after'.";
const ANCHOR_REF_SHORT = "A node id, or 'start' / 'end' for the first / last block.";

const operationInsertPosition = z.enum(['before', 'after']).optional();

/**
 * Strict pt-size match: one capture group holding the numeric points value.
 * Requires leading digits (`12pt`, `10.5pt`, `10.5 pt`); surrounding
 * whitespace tolerated (` 12pt `); rejects signs
 * (`-5pt`), leading/trailing/multi dots (`.5pt`, `12.pt`, `12.5.3pt`),
 * exponents (`1e3pt`) and wrong units (`12px`). Case-insensitive.
 */
export const FONT_SIZE_PT_REGEX = /^\s*(\d+(?:\.\d+)?)\s*pt\s*$/i;

/**
 * L-8: Convert font size from pt string (e.g. "12pt" -> 24, "10.5pt" -> 21)
 * or pass numeric half-points through.
 *
 * Unit contract (single source of truth for style + replace): bare numbers
 * are OOXML half-points (`w:sz` units, ECMA-376 file truth) on EVERY path;
 * integers pass through unchanged while floats round to the nearest integer
 * (`10.5` -> `11`) so `w:sz`/`w:szCs` always carry valid integer values;
 * points are NEVER inferred from a bare number, so `12` (number) -> `12`
 * while `"12pt"` (string) -> `24` via Math.round(pt*2). Runtime accepts ONLY numbers + pt-suffixed strings:
 * bare numeric strings (`"24"`, `"+5"`, `"1e3"`, `".5"`) yield undefined,
 * matching the schema gate below which rejects every bare string. Callers
 * (operations/style.ts, operations/replace.ts) pass user values straight
 * through parseFontSize, so style and replace agree exactly.
 * Anything else (negatives, non-finite, pt-suffixed garbage that fails the
 * strict regex) yields undefined at runtime and is rejected at the schema
 * gate. `0` / `"0pt"` -> `0` everywhere (schema-uniform; see watermark note).
 */
export function parseFontSize(sz: number | string | undefined): number | undefined {
  if (sz === undefined || sz === null) return undefined;
  if (typeof sz === 'number') {
    // Round: w:sz takes integer half-points only, so a bare float (10.5)
    // normalizes to the nearest integer (11) instead of emitting invalid XML.
    return Number.isFinite(sz) && sz >= 0 ? Math.round(sz) : undefined;
  }
  if (typeof sz === 'string') {
    const trimmed = sz.trim();
    const match = trimmed.match(FONT_SIZE_PT_REGEX);
    if (match) {
      const pt = parseFloat(match[1]);
      return Number.isFinite(pt) && pt >= 0 ? Math.round(pt * 2) : undefined;
    }
    // No Number() fallback: bare numeric strings ("24", "+5", "1e3", ".5")
    // and pt-suffixed garbage ("+5pt", ".5pt") that failed the strict regex
    // must not coerce — the schema gate rejects them, so runtime matches it.
    return undefined;
  }
  return undefined;
}

/**
 * Paragraph spacing and indents are stored in twips (20 per point, 1440 per inch). A bare number
 * is twips; a string such as "12pt" or "0.5pt" is points. Anything else yields undefined and is
 * rejected at the schema gate, so `spacingAfter: 12` can no longer silently mean 0.6 pt.
 */
export function parseTwips(value: number | string | undefined): number | undefined {
  if (value === undefined || value === null) return undefined;
  if (typeof value === 'number') return Number.isFinite(value) ? Math.round(value) : undefined;
  const match = typeof value === 'string' ? value.trim().match(FONT_SIZE_PT_REGEX) : null;
  if (!match) return undefined;
  const pt = parseFloat(match[1]);
  return Number.isFinite(pt) && pt >= 0 ? Math.round(pt * 20) : undefined;
}

/**
 * `parseTwips` for an executor. Flat settings are checked at the schema gate, but a value inside `params`
 * is not, and an unreadable one must stop the call instead of being written into the XML as "undefined".
 */
export function requireTwips(name: string, value: unknown): number {
  const twips = parseTwips(value as number | string | undefined);
  if (twips === undefined) {
    throw new Error(
      `E_VALIDATION: ${name} must be a number of twips (20 per point) or a string in points such as "12pt" (got ${JSON.stringify(value)}). ` +
        `Remedy: pass ${name}: 240 or ${name}: "12pt".`
    );
  }
  return twips;
}

const twipsOrPoints = z
  .union([
    z.number().finite(),
    z.string().regex(FONT_SIZE_PT_REGEX, 'must be a number of twips (20 per point) or a string such as "12pt"'),
  ])
  .describe('Twips (20 per point, so 240 is 12 pt), or a string in points such as "12pt".');

/** An indent may also be a share of the text width, or the section's margin on that side. */
const styleIndent = z
  .union([z.number().finite(), z.string().regex(new RegExp(`${FONT_SIZE_PT_REGEX.source}|^\\s*\\d+(\\.\\d+)?\\s*%\\s*$|^margin$`), 'must be twips, points such as "12pt", a share such as "10%", or "margin"')])
  .describe('Twips, "12pt", "10%" of the text width, or "margin" (left and right).');

/** Word's own limit for a font size: 1638 pt, which is 3276 half-points. */
export const MAX_FONT_HALF_POINTS = 3276;

/** Font size: half-points as a number, or points as a string such as "12pt". Both are bounded at 1638 pt. */
const fontSizeOrSzSchema = z.union([
  z.number().finite().nonnegative().max(MAX_FONT_HALF_POINTS, 'font size must be at most 1638 pt (3276 half-points)'),
  z
    .string()
    .regex(FONT_SIZE_PT_REGEX, 'Font size string must match format like "12pt" or "10.5pt"')
    .refine((v) => (parseFontSize(v) ?? 0) <= MAX_FONT_HALF_POINTS, 'font size must be at most 1638 pt (3276 half-points)'),
]).describe('Font size: a number of half-points (24 is 12 pt) or a string in points such as "12pt"; at most 1638 pt.');

/**
 * Border width: a whole number of eighths of a point (8 is 1 pt), 1 to 96 (ECMA-376 gives 2 to 96 for page borders;
 * the writers have always accepted 1). A string such as "12pt" is not a border width.
 */
const borderSizeSchema = z
  .number('border width is a whole number of eighths of a point, e.g. 8 for 1 pt')
  .int('border width is a whole number of eighths of a point, e.g. 8 for 1 pt')
  .min(BORDER_WIDTH_MIN, 'border width must be at least 1 (an eighth of a point)')
  .max(BORDER_WIDTH_MAX, 'border width must be at most 96 (12 pt)')
  .describe('Border width in eighths of a point (8 is 1 pt), a whole number from 1 to 96.');

/** A colour field: the accepted forms are checked with the same helper the writers use. */
const colourFieldCache = new Map<string, ReturnType<typeof buildColourField>>();
function buildColourField(options: ColourOptions, max: number) {
  return z
    .string()
    .max(max)
    .regex(new RegExp(colourPattern(options)), `color must be ${colourForms(options)}`)
    .describe(colourDescription(options));
}
// One shared instance per option set: the published catalog then holds each colour pattern once, as a shared definition.
function colourField(options: ColourOptions = {}, max = 32) {
  const key = `${JSON.stringify(options)}|${max}`;
  let field = colourFieldCache.get(key);
  if (!field) {
    field = buildColourField(options, max);
    colourFieldCache.set(key, field);
  }
  return field;
}

/** A width that may follow the page. A number keeps the unit of its operation. */
const pageWidth = z.union([z.number().int().positive().max(100_000_000), z.string().max(32)]).describe('A number (EMU for a picture, twips for a table), "text" or "column" (the text column), "page", "50%" or "120mm".').optional();
const pictureHeightField = z.union([z.number().int().positive().max(100_000_000), z.string().max(32)]).describe('A picture\'s height: EMU, or "20mm".').optional();

/** Paragraph flag: true on, false explicitly off, null back to the paragraph style's setting. */
const paragraphFlag = z.boolean().nullable().describe('true on, false off, null back to the style.');

/** One instance, so that the published catalog holds the border once. */
const paragraphBorder = z.object({
  style: z.enum(BORDER_LINES).optional(),
  sz: z.number().int().min(BORDER_WIDTH_MIN).max(BORDER_WIDTH_MAX).describe('Width in eighths of a point (8 is 1 pt).').optional(),
  color: colourField({ allowAuto: true }).optional(),
  space: z.number().int().min(0).max(BORDER_SPACE_MAX).describe('Space to the text, in points.').optional(),
}).strict().describe('Paragraph border: line style (single), width in eighths of a point (12), colour, space to the text in points (1).').optional();
const paragraphBorders = { borderTop: paragraphBorder, borderBottom: paragraphBorder, borderLeft: paragraphBorder, borderRight: paragraphBorder, borderBox: paragraphBorder };
const placeholderKey = z.union([z.literal(true), z.object({ name: z.string().min(1).max(29).optional() }).strict()])
  .describe('The words are a placeholder: true, or {"name"} for the name that fill takes (letters, digits, _).')
  .optional();


/** A length in twips or points that may be negative. */
const signedLength = z.union([z.number().finite(), z.string().regex(/^-?\d+(\.\d+)?pt$/, 'must be a number of twips (20 per point) or a string such as "1pt"')]);
const designKeys = {
  fill: z.union([z.literal('none'), colourField({ allowAuto: true })]).describe("Paragraph background colour; 'none' removes it.").optional(),
  caps: z.boolean().optional(),
  smallCaps: z.boolean().optional(),
  letterSpacing: signedLength.describe('Space between letters, twips or "1pt"; negative is tighter.').optional(),
  tabStops: z.array(z.object({
    position: signedLength.describe('Twips, or a length such as "12pt".'),
    align: z.enum(['left', 'center', 'right', 'decimal', 'bar', 'clear']).optional(),
    leader: z.enum(['none', 'dot', 'hyphen', 'underscore', 'middleDot']).optional(),
  }).strict()).max(64).describe('Tab stops from the left margin; replaces those of the paragraph.').optional(),
};

const styleProperties = z.object({
  ...paragraphBorders,
  ...designKeys,
  bold: z.boolean().optional(),
  italic: z.boolean().optional(),
  underline: z.boolean().optional(),
  strikethrough: z.boolean().optional(),
  doubleStrikethrough: z.boolean().optional(),
  vertAlign: z.enum(['superscript', 'subscript', 'baseline']).optional(),
  alignment: z.enum(['left', 'center', 'right', 'both', 'justify']).optional(),
  keepWithNext: paragraphFlag.optional(),
  keepLines: paragraphFlag.optional(),
  pageBreakBefore: paragraphFlag.optional(),
  contextualSpacing: paragraphFlag.optional(),
  color: colourField({ allowAuto: true }).optional(),
  fontSize: fontSizeOrSzSchema.optional(),
  sz: fontSizeOrSzSchema.optional(),
  fontFamily: z.string().max(128).optional(),
  highlight: z.enum(HIGHLIGHT_COLOURS).optional(),
  lineSpacing: z.union([z.number().positive(), z.string().regex(/^\d+(\.\d+)?pt$/)]).describe('240ths of a line (240 single, 360 one and a half, 480 double), or a fixed height such as "12pt".').optional(),
  lineRule: z.enum(['auto', 'exact', 'atLeast']).describe('With lineSpacing: exact or atLeast read it as a height ("12pt", or twips); "12pt" alone is exact.').optional(),
  spacingBefore: twipsOrPoints.optional(),
  spacingAfter: twipsOrPoints.optional(),
  indentLeft: styleIndent.optional(),
  indentRight: styleIndent.optional(),
  indentFirstLine: styleIndent.optional(),
  indentHanging: styleIndent.optional(),
  // Word-level span gate: styles only the matched substring (run splitting
  // in operations/style.ts). Flat op.match wins over properties/params
  // nesting; a nested match must never silently degrade to whole-paragraph.
  match: z.string().min(1).max(1000).optional().describe('Word-level span: style only this literal substring (run splitting); an absent match fails with E_NOT_FOUND.'),
  matchAll: z.boolean().optional().describe('Style every occurrence of match (default false: first occurrence only).'),
  matchCase: z.boolean().optional().describe('Case-sensitive match (default true: pass false for case-insensitive).'),
  regex: z.boolean().optional().describe('match is a regular expression (default false).'),
}).catchall(z.unknown());

/** One shared instance so the generated JSON schema carries the description once ($ref). */
const seriesColorField = z.string().max(16).describe('Series colour: 6 hex digits (# optional) or a name: red, green, blue, black, white, yellow, orange, gray, purple. Otherwise the guide palette colour is used when there is one.').optional();

/** Where a floating picture goes. */
const picturePlace = {
  x: z.union([z.number().int(), z.string().max(32)]).describe('Floating picture: left, center, right, EMU or "20mm".').optional(),
  y: z.union([z.number().int(), z.string().max(32)]).describe('Floating picture: top, center, bottom, EMU or "20mm".').optional(),
  relativeTo: z.enum(['page', 'margin']).describe('What x and y count from (default margin).').optional(),
};

/** Shared image/chart compat shapes for insert rewriting (M3 backward-compat). */
const insertChartSeries = z.object({
  name: z.string().max(500),
  values: z.array(z.number()).max(1_000).describe('The numbers of the series, in the data\'s own units.'),
  color: seriesColorField,
}).catchall(z.unknown());

const insertWrapMode = z.enum(['inline', 'square', 'tight', 'through', 'topAndBottom', 'behindText', 'inFrontOfText']);

const tableCellPadding = z.object({
  top: z.number().int().nonnegative().describe('Twips.').optional(),
  left: z.number().int().nonnegative().describe('Twips.').optional(),
  bottom: z.number().int().nonnegative().describe('Twips.').optional(),
  right: z.number().int().nonnegative().describe('Twips.').optional(),
}).strict().refine(
  (obj) => obj.top !== undefined || obj.left !== undefined || obj.bottom !== undefined || obj.right !== undefined,
  { message: 'cellPadding object must contain at least one valid side (top, bottom, left, right)' }
);

const insertParams = z.object({
  cellPadding: z.union([z.number().int().nonnegative(), tableCellPadding]).describe('Space inside each cell, in twips: one number for all sides, or {top, left, bottom, right}.').optional(),
}).catchall(z.unknown());

/**
 * Who and when a revision or comment is attributed to. Both are optional: the author falls back
 * to the document default (settings.defaultAuthor, set per run or per session) and the date to
 * the current time, or to the pinned stamp when output is reproducible.
 */
const revisionAuthor = z.string().trim().min(1).max(128).optional();
const revisionDate = z
  .string()
  .regex(/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?(Z|[+-]\d{2}:\d{2})$/, 'date must be an ISO 8601 timestamp such as 2026-10-24T09:30:00Z')
  .refine((value) => !Number.isNaN(Date.parse(value)), 'date must be a real calendar date and time')
  .optional();

/**
 * Tracking for one operation. `trackChanges` wins over the document's Track Changes setting (`w:trackRevisions`), so
 * an edit can be recorded as a revision in a document where tracking is off; `author` and `date` attribute it. Every
 * action that Word can record takes them (see tracking-policy.ts); an operation Word cannot record is applied and
 * listed in the batch result's `notTracked`.
 */
const trackChanges = z.boolean().describe('Record this edit as a tracked change (true) or not (false), whatever the document setting is.').optional();
const tracking = { trackChanges, author: revisionAuthor, date: revisionDate };

const cellContent = z.union([z.string().max(10_000), z.array(z.string().max(10_000)).min(1).max(100)]);

/** A sample picture drawn for ASTra, which stands instead of a file or its bytes. */
const sampleKey = z.literal('logo').describe("Instead of filePath or fileData: a sample logo, and the picture place 'logo' unless placeholder names another.").optional();

const insertOp = z.object({
  action: z.literal('insert'),
  // M3: 'image'/'chart' are accepted here for backward-compat and mapped by
  // operation-engine routeOperation to the dedicated image/chart ops
  // (explicit rewrite, never silent). Prefer the dedicated
  // {action:'image',operation:'insert',...} / {action:'chart',...} shapes for
  // new code; insert+type:image/chart keeps old batches working.
  type: z.enum(['paragraph', 'pageBreak', 'sectionBreak', 'table', 'xml', 'divider', 'horizontalRule', 'image', 'chart']),
  // Anchor/position are optional here so header/footer inserts (which the
  // engine appends in call order without ever reading them) need no dummy
  // anchor. Body inserts still require both — enforced by the strict
  // validators below, not by this shape.
  anchor: z.string().min(1).max(256).describe(ANCHOR_REF_DESCRIPTION).optional(),
  position: operationInsertPosition,
  text: z.string().max(500_000).optional(),
  markdown: z.boolean().describe('Read text as inline Markdown (**bold**, *italic*, links) with \\(formulas\\), as a table cell does. Without it, text is written as typed.').optional(),
  xml: z.string().max(500_000).optional(),
  id: z.string().min(1).max(256).optional(),
  placeholder: placeholderKey,
  headers: z.array(cellContent).max(100).optional().describe('Table header row (repeats on each page). With rows and no headers the table has no header row.'),
  rows: z.array(z.array(cellContent).max(100)).max(1_000).optional().describe('Table body rows; every row has as many cells as headers and as every other row. A cell is a text, or a list of texts for several paragraphs.'),
  cellPadding: z.union([z.number().int().nonnegative(), tableCellPadding]).describe('Space inside each cell, in twips: one number for all sides, or {top, left, bottom, right}.').optional(),
  tableStyle: z.string().max(128).describe('Table: a table style of the document (default TableGrid).').optional(),
  characterStyle: z.string().min(1).max(128).describe('Paragraph: a character style for the new text, such as Strong.').optional(),
  style: z.string().min(1).max(128).describe('Paragraph: its paragraph style, such as "Heading 1".').optional(),
  widths: z.union([z.array(z.number().int().positive()).max(100), z.array(z.string().max(16)).max(100)]).describe('Table: column widths, one each: twips, or shares such as "30%".').optional(),
  columnWidths: z.union([z.array(z.number().int().positive()).max(100), z.array(z.string().max(16)).max(100)]).describe('Table: column widths, one each: twips, or shares such as "30%".').optional(),
  indent: z.union([z.number().int(), z.string().max(32)]).describe('Table: distance from the left margin, twips or "10mm".').optional(),
  columnAlign: z.array(z.enum(['left', 'center', 'right'])).max(100).describe('Table: the alignment of each column.').optional(),
  borders: z.enum(['all', 'none']).describe("Table: 'none' for a table without lines.").optional(),
  color: colourField({ allowAuto: true }).optional(),
  thickness: z.number().describe('Divider: thickness in eighths of a point (8 is 1 pt; default 12).').optional(),
  lineStyle: z.string().max(32).optional(),
  spacingBefore: twipsOrPoints.optional(),
  spacingAfter: twipsOrPoints.optional(),
  breakType: z.enum(['nextPage', 'nextColumn', 'continuous', 'evenPage', 'oddPage']).describe('sectionBreak: where the next section starts (default nextPage). pageBreak: nextColumn for a column break.').optional(),
  columns: z.number().int().min(1).max(12).describe('sectionBreak: columns of the section that starts after the break (1 to 12); without it that section keeps the columns it had. Pass breakType continuous to change columns on the same page.').optional(),
  spacing: z.number().describe('sectionBreak with columns: space between the columns, in twips (default 720, half an inch).').optional(),
  // M3 backward-compat args for type:'image'/'chart' (forwarded by the engine
  // rewrite to executeImage/executeChart). Absent for other types.
  fileData: z.string().max(20_000_000).optional(),
  sample: sampleKey,
  width: pageWidth,
  height: pictureHeightField,
  widthEmu: z.number().int().positive().max(100_000_000).describe('Width in EMU (914400 per inch).').optional(),
  heightEmu: z.number().int().positive().max(100_000_000).describe('Height in EMU (914400 per inch).').optional(),
  // Chart size in inches (0.1 to 22; the engine checks the range and refuses with a remedy). Give either the Emu or
  // the In form of a dimension, not both.
  widthIn: z.number().describe('Chart width in inches.').optional(),
  heightIn: z.number().describe('Chart height in inches.').optional(),
  // Chart types: 2D default ('column' when omitted) + opt-in 3D, enumerated
  // from the engine's single source of truth.
  chartType: z.enum(SUPPORTED_CHART_2D_AND_3D_TYPES).optional(),
  holeSize: z.number().int().min(1).max(90).describe('Doughnut hole, in percent of the diameter (1 to 90).').optional(),
  title: z.string().max(1_000).optional(),
  categories: z.array(z.string().max(500)).max(1_000).optional(),
  series: z.array(insertChartSeries).max(100).optional(),
  view3D: z.record(z.string(), z.unknown()).optional(),
  shape: z.string().max(32).optional(),
  wrapMode: insertWrapMode.optional(),
  ...picturePlace,
  captionText: z.string().max(5_000).optional(),
  label: z.string().min(1).max(30).describe('With captionText: numbers the caption with a field, citable by this name. A table caption that begins with Figure is counted with the figures.').optional(),
  startAt: z.number().int().min(1).max(32767).describe('With label: the number this caption takes; the later captions count on from it.').optional(),
  // R-42: table caption placement ('above' default | 'below'). Accepted at
  // the gate so table inserts can request a below-table caption; honored by
  // the table caption path (operations/table.ts setCaption, adjacent to
  // updateCell). Bad values fail closed here with E_VALIDATION.
  captionPosition: z.enum(['above', 'below']).optional(),
  // Table inserts only: keep rows together (cantSplit + tblHeader + keepNext
  // chaining). Explicit wins; otherwise the guide applies; else legacy.
  keepTogether: z.boolean().optional(),
  // Table inserts only: bold the header row text. Explicit wins; otherwise the guide's
  // tables.headerBold applies; otherwise bold.
  headerBold: z.boolean().optional(),
  // Table inserts only: header fill and the fill of every other body row (hex). Explicit wins over the guide's tables.headerFill and alternatingFill.
  headerFill: colourField({}, 32).optional(),
  zebraFill: colourField({}, 32).optional(),
  altText: z.string().max(5_000).optional(),
  // Paragraph inserts may opt into revision markup (runs wrapped in w:ins);
  // the engine honors it for type:'paragraph' and fails closed otherwise.
  trackChanges: z.boolean().optional(),
  author: revisionAuthor,
  date: revisionDate,
  // Destination store for header/footer routing, honored by the insert path
  // (flat or params-nested values, nested wins on conflict; bad values fail
  // closed here with E_VALIDATION).
  target: z.enum(['body', 'header', 'footer']).optional(),
  pageType: z.enum(['default', 'first', 'even']).optional(),
  sectionIndex: sectionNumber.optional(),
  expectedVersion,
  // Optional free-form params bag; the insert path honors routing keys
  // nested here exactly like the flat values above.
  params: insertParams.optional(),
}).strict();

const replaceOp = z.object({
  action: z.literal('replace'),
  target: z.string().min(1).max(256),
  text: z.string().max(500_000),
  markdown: z.boolean().describe('Read text as inline Markdown (**bold**, *italic*, links) with \\(formulas\\), as a table cell does. Without it, text is written as typed.').optional(),
  find: z.string().min(1).max(1000).describe('Replace only this text; text takes its place.').optional(),
  occurrence: z.number().int().min(1).describe('With find: which match, from 1.').optional(),
  all: z.boolean().describe('With find: every match.').optional(),
  matchCase: z.boolean().describe('With find: default true.').optional(),
  preserveFormatting: z.boolean().optional(),
  removeFields: z.boolean().describe('Allows turning a field (page number, reference, date) into plain text.').optional(),
  trackChanges: z.boolean().optional(),
  author: revisionAuthor,
  date: revisionDate,
  fontSize: fontSizeOrSzSchema.optional(),
  sz: fontSizeOrSzSchema.optional(),
  expectedVersion,
  params: nestedParams,
}).strict();

const deleteOp = z.object({
  action: z.literal('delete'),
  target: nodeIdOrList,
  strict: z.boolean().optional(),
  references: z.enum(['convert-to-text', 'remove']).describe('When something cited is deleted: keep its references as plain text, or remove them. Without this the delete is refused.').optional(),
  trackChanges: z.boolean().optional(),
  author: revisionAuthor,
  date: revisionDate,
  expectedVersion,
  params: nestedParams,
}).strict();

const styleOp = z.object({
  action: z.literal('style'),
  ...tracking,
  target: nodeIdOrList,
  properties: styleProperties.optional(),
  params: styleProperties.optional(),
  ...paragraphBorders,
  ...designKeys,
  placeholder: placeholderKey,
  bold: z.boolean().optional(),
  italic: z.boolean().optional(),
  underline: z.boolean().optional(),
  strikethrough: z.boolean().optional(),
  doubleStrikethrough: z.boolean().optional(),
  vertAlign: z.enum(['superscript', 'subscript', 'baseline']).optional(),
  alignment: z.enum(['left', 'center', 'right', 'both', 'justify']).optional(),
  keepWithNext: paragraphFlag.optional(),
  keepLines: paragraphFlag.optional(),
  pageBreakBefore: paragraphFlag.optional(),
  contextualSpacing: paragraphFlag.optional(),
  color: colourField({ allowAuto: true }).optional(),
  fontSize: fontSizeOrSzSchema.optional(),
  sz: fontSizeOrSzSchema.optional(),
  fontFamily: z.string().max(128).optional(),
  highlight: z.enum(HIGHLIGHT_COLOURS).optional(),
  lineSpacing: z.union([z.number().positive(), z.string().regex(/^\d+(\.\d+)?pt$/)]).describe('240ths of a line (240 single, 360 one and a half, 480 double), or a fixed height such as "12pt".').optional(),
  lineRule: z.enum(['auto', 'exact', 'atLeast']).describe('With lineSpacing: exact or atLeast read it as a height ("12pt", or twips); "12pt" alone is exact.').optional(),
  spacingBefore: twipsOrPoints.optional(),
  spacingAfter: twipsOrPoints.optional(),
  indentLeft: styleIndent.optional(),
  indentRight: styleIndent.optional(),
  indentFirstLine: styleIndent.optional(),
  indentHanging: styleIndent.optional(),
  // Word-level span gate (flat; wins over properties/params nesting).
  match: z.string().min(1).max(1000).optional().describe('Word-level span: style only this literal substring (run splitting); an absent match fails with E_NOT_FOUND.'),
  matchAll: z.boolean().optional().describe('Style every occurrence of match (default false: first occurrence only).'),
  matchCase: z.boolean().optional().describe('Case-sensitive match (default true: pass false for case-insensitive).'),
  regex: z.boolean().optional().describe('match is a regular expression (default false).'),
  expectedVersion,
}).strict();

const clearFormatOp = z.object({
  action: z.literal('clearFormat'),
  ...tracking,
  target: nodeIdOrList,
  expectedVersion,
  params: nestedParams,
}).strict();

const moveOp = z.object({
  action: z.literal('move'),
  ...tracking,
  target: nodeIdOrList,
  anchor: z.string().min(1).max(256).describe(ANCHOR_REF_SHORT),
  position,
  expectedVersion,
  params: nestedParams,
}).strict();

/**
 * M1: canonical engine-supported table sub-ops (single source mirrored from
 * backend/operations/table.ts switch + operation-engine route).
 * Flat `operation`/`op` are enums (typos rejected at the schema gate with
 * remedy); `params` stays a free record for args (engine validates deep
 * values). Engine case list: updateCell/setCaption/addRow/deleteRow/addColumn/
 * deleteColumn/mergeCells/splitCell/setBorder/setShading/setColumnWidths/
 * setColumnWidth/setHeaderRepeat/setCantSplit/setVerticalAlign/
 * setCellShading/setRowHeight/setCellAlignment/setCellPadding/
 * setCellTextColor/setKeepTogether.
 */
const tableSubOp = z.enum([
  'updateCell',
  'setCaption',
  'addRow',
  'deleteRow',
  'addColumn',
  'deleteColumn',
  'mergeCells',
  'splitCell',
  'setBorder',
  'setShading',
  'setColumnWidths',
  'setColumnWidth',
  'setHeaderRepeat',
  'setCantSplit',
  'setVerticalAlign',
  'setCellShading',
  'setRowHeight',
  'setRowHeights',
  'setTableWidth',
  'setCellAlignment',
  'setTableAlignment',
  'setCellPadding',
  'setCellTextColor',
  'setKeepTogether',
]);

const tableAlignmentSchema = z.preprocess(
  (val) => (typeof val === 'string' ? val.toLowerCase() : val),
  z.enum(['left', 'center', 'right'])
);

const tableOp = z.object({
  action: z.literal('table'),
  target: z.string().min(1).max(256).optional(),
  tableId: z.string().min(1).max(256).optional(),
  operation: tableSubOp.describe(describeTableSubOpKeys()).optional(),
  op: tableSubOp.describe('Alias of operation.').optional(),
  trackChanges: z.boolean().optional(),
  author: revisionAuthor,
  date: revisionDate,
  params: nestedParams,
  // Rows and columns are numbered from 1, as in the inspect grid (r1c1) and the cell addresses.
  rowIndex: z.number().int().describe('Row number, counting from 1 (row 1 is the first row, usually the header).').optional(),
  colIndex: z.number().int().describe('Column number, counting from 1.').optional(),
  // Short aliases for rowIndex/colIndex (engine resolves row->rowIndex, col->colIndex).
  row: z.number().int().describe('Alias of rowIndex (counting from 1).').optional(),
  col: z.number().int().describe('Alias of colIndex (counting from 1).').optional(),
  columnIndex: z.number().int().describe('Alias of colIndex (counting from 1).').optional(),
  match: z.string().min(1).max(1000).describe('setCellShading, setCellTextColor, setCellAlignment, setVerticalAlign: only the cells whose text holds this.').optional(),
  matchCase: z.boolean().describe('With match: default true.').optional(),
  regex: z.boolean().describe('With match: it is a regular expression.').optional(),
  text: z.string().max(100_000).optional(),
  removeFields: z.boolean().describe('updateCell, setCaption: as in replace.').optional(),
  cells: z.array(z.string().max(100_000)).max(100).describe('addRow: the text of the new cells, from the first column.').optional(),
  afterIndex: z.number().int().describe('addRow: insert after this row number, 0 for above the first; addColumn: after this column number (counting from 1; default the last).').optional(),
  index: z.number().int().describe('deleteRow, deleteColumn: the number to remove.').optional(),
  fill: colourField({}, 32).optional(),
  headerFill: colourField({}, 32).optional(),
  zebra: z.boolean().optional(),
  // Explicit header/single-cell text color for setShading/setCellShading
  // (flat or params-nested; wins over the guide per the precedence invariant).
  textColor: colourField({}, 32).optional(),
  widths: z.union([z.array(z.number()).max(100), z.array(z.string().max(16)).max(100)]).describe('Column widths, one each: twips (1440 per inch), or shares of the table width such as "30%".').optional(),
  columnWidths: z.union([z.array(z.number()).max(100), z.array(z.string().max(16)).max(100)]).describe('Column widths, one each: twips (1440 per inch), or shares of the table width such as "30%".').optional(),
  width: pageWidth,
  indent: z.union([z.number().int(), z.string().max(32)]).describe('setTableAlignment: distance from the left margin.').optional(),
  height: z.number().int().positive().describe('setRowHeight: twips (1440 per inch).').optional(),
  rule: z.enum(['atLeast', 'exact', 'auto']).optional(),
  // 0.5.3 whole-table layout. Ranges are checked by the engine with a remedy.
  widthIn: z.number().describe('setTableWidth: inches; give one of widthIn, widthPercent, widthTwips.').optional(),
  widthPercent: z.number().describe('setTableWidth: 1 to 100, of the text width.').optional(),
  widthTwips: z.number().int().describe('setTableWidth: twips (1440 per inch).').optional(),
  columns: z.union([z.enum(['scale', 'keep']), z.number().int().min(1).max(63)]).describe('setTableWidth: scale (default) or keep. splitCell: how many columns.').optional(),
  rows: z.number().int().min(1).max(63).describe('splitCell: how many rows (a divisor of the rows a merged cell covers).').optional(),
  heightIn: z.number().describe('setRowHeights: inches; or heightTwips; none with rule auto.').optional(),
  heightTwips: z.number().int().describe('setRowHeights: twips (1440 per inch); or heightIn.').optional(),
  border: z.string().max(32).optional(),
  val: z.string().max(16).describe('setBorder: the line style (default single); none or nil removes.').optional(),
  color: colourField({ allowAuto: true }).optional(),
  sz: borderSizeSchema.optional(),
  vAlign: z.string().max(16).optional(),
  align: tableAlignmentSchema.optional(),
  alignment: tableAlignmentSchema.optional(),
  padding: z.union([z.number().int().nonnegative(), tableCellPadding]).describe('Space inside each cell, in twips: one number for all sides, or {top, left, bottom, right}.').optional(),
  fromRow: z.number().int().describe('mergeCells: first row of the range.').optional(),
  fromCol: z.number().int().describe('mergeCells: first column of the range.').optional(),
  toRow: z.number().int().describe('mergeCells: last row (default fromRow).').optional(),
  toCol: z.number().int().describe('mergeCells: last column (default fromCol).').optional(),
  // R-42: table caption args (setCaption, adjacent to updateCell).
  // captionPosition defaults to 'above' at the engine honor site.
  captionText: z.string().max(5_000).optional(),
  label: z.string().min(1).max(30).describe('With captionText: numbers the caption with a field, citable by this name. A table caption that begins with Figure is counted with the figures.').optional(),
  startAt: z.number().int().min(1).max(32767).describe('With label: the number this caption takes; the later captions count on from it.').optional(),
  captionPosition: z.enum(['above', 'below']).optional(),
  expectedVersion,
}).strict();

const sectionOp = z.object({
  action: z.literal('section'),
  ...tracking,
  operation: z.enum(['setColumns', 'split', 'merge']),
  target: z.string().min(1).max(256).optional(),
  sectionIndex: sectionNumber.optional(),
  columns: z.number().int().min(1).max(12).describe('Number of columns (1 to 12).').optional(),
  spacing: z.number().describe('Space between columns, in twips (default 720, half an inch).').optional(),
  separator: z.boolean().optional(),
  fitMedia: z.boolean().optional(),
  expectedVersion,
  params: nestedParams,
}).strict();

const pageLength = z.union([z.number(), z.string()]);
export const pageSizeField = z.union([
  z.string(),
  z.object({ width: pageLength, height: pageLength }).strict(),
]);
export const pageMarginsField = z.union([
  pageLength,
  z.object({
    top: pageLength.optional(),
    bottom: pageLength.optional(),
    left: pageLength.optional(),
    right: pageLength.optional(),
    header: pageLength.optional(),
    footer: pageLength.optional(),
    gutter: pageLength.optional(),
  }).strict(),
]);

/** The page of a new document: paper, orientation and margins. Without it the page is Letter, portrait, with the Letter margins. */
export const newPageField = z
  .object({
    size: pageSizeField.optional(),
    orientation: z.enum(['portrait', 'landscape']).optional(),
    margins: pageMarginsField.optional(),
  })
  .strict()
  .describe('Page: size, orientation, margins. Default Letter portrait.');
const pageSetupFields = {
  orientation: z.enum(['portrait', 'landscape']).optional(),
  paperSize: pageSizeField.optional(),
  margins: pageMarginsField.optional(),
  gutterPosition: z.enum(['left', 'top']).optional(),
  mirrorMargins: z.boolean().optional(),
  hyphenation: z.boolean().describe('Break long words at line ends, in the whole document.').optional(),
  columns: z.number().int().min(1).max(12).describe('Number of columns (1 to 12).').optional(),
  pageNumberStart: z.union([z.number().int().min(0).max(32767), z.literal('continue')]).describe("The section's first page number; {pages} counts from here.").optional(),
  sectionIndex: sectionNumber.optional(),
  target: z.string().min(1).max(256).optional(),
  fitMedia: z.boolean().optional(),
  bleed: z.literal(true).describe('The section reaches every edge of the paper, for a cover: all margins are 0 and the section keeps no room for a header or footer, in Word too. Not with margins.').optional(),
};
const pageSetupOp = z.object(
  {
    action: z.literal('pageSetup'),
    ...tracking,
    params: z.object({ ...pageSetupFields, ...tracking }, { error: namingReplacements(REPLACED_PAGE_SETUP_FIELDS) }).strict().optional(),
    ...pageSetupFields,
    expectedVersion,
  },
  { error: namingReplacements(REPLACED_PAGE_SETUP_FIELDS) }
).strict();

const namedStyleOp = z.object({
  action: z.literal('namedStyle'),
  ...tracking,
  operation: z.enum(['apply', 'create', 'modify']).describe("apply: put the style on target. create: make a style named styleName. modify: change the formatting of the style that styleName names."),
  styleName: z.string().min(1).max(128),
  target: nodeIdOrList.optional().describe('apply: the paragraph ids that take the style.'),
  kind: z.enum(['paragraph', 'character', 'table']).describe('create: a paragraph style (default), a character style, which formats words, or a table style.').optional(),
  tableBorders: z.object({ top: paragraphBorder, bottom: paragraphBorder, left: paragraphBorder, right: paragraphBorder, insideH: paragraphBorder, insideV: paragraphBorder }).strict().describe('Table style: its lines around the table and between rows (insideH) and columns (insideV).').optional(),
  headerRow: z.object({ bold: z.boolean().optional(), color: colourField({ allowAuto: true }).optional(), fill: colourField({ allowAuto: true }).optional(), borderBottom: paragraphBorder }).strict().describe('Table style: the look of the header row.').optional(),
  bandFill: colourField({ allowAuto: true }).describe('Table style: the fill of every other row.').optional(),
  basedOn: z.string().min(1).max(128).describe('create, modify: the style this one builds on (default Normal, or DefaultParagraphFont for a character style).').optional(),
  next: z.string().min(1).max(128).describe('create, modify: the paragraph style that follows when a person presses Enter.').optional(),
  properties: styleProperties.omit({ match: true, matchAll: true, matchCase: true, regex: true }).strict().describe('create, modify: the formatting, with the keys of the style operation (bold, color, fontSize, fontFamily, alignment, spacingBefore, indentFirstLine, borderBottom, fill, tabStops, keepWithNext, caps ...).').optional(),
  match: z.string().min(1).max(1_000).describe('With a character style: the words that take it').optional(),
  matchAll: z.boolean().optional(),
  matchCase: z.boolean().optional(),
  expectedVersion,
}).strict();

const fieldOp = z.object({
  action: z.literal('field'),
  ...tracking,
  operation: z.enum(['insertTOC', 'insertPageNumber', 'insertWordCount', 'insertRef', 'setLabel', 'setNumbering', 'updateFields']),
  equationFormat: z.string().min(3).max(34).describe("setNumbering: '({n})' (default), '[{n}]', '{n}' or '({chapter}.{n})'.").optional(),
  restart: z.enum(['none', 'heading1', 'heading2']).describe('setNumbering: start equation numbers again after these headings.').optional(),
  prefixes: z.object({ eq: z.string().max(30), fig: z.string().max(30), tab: z.string().max(30), sec: z.string().max(30) }).partial().strict().describe("setNumbering: the words of 'full' references.").optional(),
  anchor: z.string().min(1).max(256).describe(ANCHOR_REF_SHORT).optional(),
  offset: z.number().int().min(0).describe('insertRef: character position in the paragraph; the end without it. setLabel on a footnote: the mark at or after it. A formula counts as no characters.').optional(),
  kind: z.enum(['eq', 'fig', 'tab', 'sec', 'fn', 'page']).describe('insertRef and setLabel: what is cited.').optional(),
  label: z.string().min(1).max(30).describe('insertRef and setLabel: its name; letters, digits, _ - :.').optional(),
  format: z.enum(['number', 'bracketed', 'mark', 'full', 'page']).describe("insertRef: '3', '(3)', a footnote mark, 'Figure 3' or the page number.").optional(),
  strict: z.boolean().describe("insertRef: refuse an unknown label instead of writing '??'.").optional(),
  position: operationInsertPosition,
  title: z.string().max(1_000).optional(),
  levels: z.number().int().min(1).max(9).describe('Table of contents: heading levels to list, 1 to 9.').optional(),
  placeholderText: z.string().min(1).max(1_000).describe('insertTOC: show this text until Word builds the entries; no heading is needed.').optional(),
  // Destination store for header/footer routing, honored by the field path
  // (flat or params-nested; bad values fail closed here with E_VALIDATION).
  target: z.enum(['body', 'header', 'footer']).optional(),
  pageType: z.enum(['default', 'first', 'even']).optional(),
  sectionIndex: sectionNumber.optional(),
  expectedVersion,
  params: nestedParams,
}).strict();

const equationOp = z.object({
  action: z.literal('equation'),
  ...tracking,
  operation: z.enum(['insert', 'replace']),
  latex: z.string().min(1).max(50_000),
  anchor: z.string().min(1).max(256).describe(ANCHOR_REF_SHORT).optional(),
  position: operationInsertPosition,
  target: z.string().min(1).max(256).optional(),
  find: z.string().min(1).max(50_000).describe('replace: the LaTeX of the formula to change, when the paragraph holds more than one.').optional(),
  id: z.string().min(1).max(256).optional(),
  mode: z.enum(['auto', 'latex', 'plain']).optional(),
  number: z.string().min(1).max(20).describe("insert: 'auto' numbers the equation; 'auto-sub' letters each line (3a, 3b); other text is its number (A.1). Default 'none'.").optional(),
  label: z.string().min(1).max(30).describe('insert: a name to cite it by; letters, digits, _ - :. A labelled equation is numbered.').optional(),
  numberSide: z.enum(['left', 'right']).optional(),
  expectedVersion,
  params: nestedParams,
}).strict();

const listOp = z.object({
  action: z.literal('list'),
  ...tracking,
  operation: z.enum(['create', 'continue', 'changeLevel', 'remove', 'setMarker']).describe('setMarker: the colour and size of the bullets or numbers of the list that target is in, for all its items (with level, of that level only).'),
  target: nodeIdOrList,
  markerColor: colourField({ allowAuto: true }).describe("create, setMarker: the colour of the bullets or numbers; 'auto' follows the text. With create the list is a list of its own.").optional(),
  markerSize: fontSizeOrSzSchema.describe("create, setMarker: their size, in half-points or as '12pt'.").optional(),
  listType: z.enum(['bullet', 'numbered', 'outline']).describe('outline: 1, 1.1, 1.1.1; a heading takes its heading level.').optional(),
  previousNodeId: z.string().min(1).max(256).optional(),
  start: z.union([z.number().int().min(0).max(32767), z.string().max(60).regex(/^\d{1,5}(\.\d{1,5}){0,8}$/)]).describe("create, numbered or outline: the number of the first item; the list does not go on from an earlier one. '3.2.1' gives a number for each level, from level 1.").optional(),
  level: z.number().int().min(0).max(9).describe('List level, counting from 1 (1 is the top level, up to 9). changeLevel also takes 0 to take the paragraph out of the list.').optional(),
  delta: z.number().int().min(-9).max(9).describe('changeLevel: move this many levels deeper (positive) or shallower (negative); below level 1 leaves the list.').optional(),
  expectedVersion,
  params: nestedParams,
}).strict();

const headerFooterOp = z.object({
  action: z.literal('headerFooter'),
  ...tracking,
  operation: z.enum(['set', 'remove']),
  targetType: z.enum(['header', 'footer']),
  pageType: z.enum(['default', 'first', 'even']).optional(),
  text: z.string().max(50_000).optional(),
  xmlContent: z.string().max(500_000).optional(),
  sectionIndex: sectionNumber.describe('The section, counted from 1. Without it: every section except a cover that bleeds to the paper edge; a first-page header or footer is that of section 1.').optional(),
  alignment: z.enum(['left', 'center', 'right']).describe('Places a text without tabs. Not with a tab in text: the tabs already place their parts.').optional(),
  numberFormat: z.string().max(32).optional(),
  placeholder: placeholderKey,
  match: z.string().min(1).max(1_000).describe('With placeholder: the words of the text that are the placeholder (all of them when left out).').optional(),
  expectedVersion,
}).strict();

/**
 * Chart-specific remedy for a schema-level chartType enum failure. Batch
 * wrappers otherwise replace it with their generic "canonical shapes" line.
 */
export function chartTypeSchemaRemedy(detail: string): string | undefined {
  if (!/chartType/i.test(detail)) return undefined;
  return `use one of ${SUPPORTED_CHART_2D_AND_3D_TYPES.join(' | ')}; omit chartType to keep an existing stacked/percent chart's grouping or a doughnut's hole, or delete and re-insert the chart with the desired type`;
}

export function chartHoleSizeSchemaRemedy(detail: string): string | undefined {
  if (!/holeSize/i.test(detail)) return undefined;
  return 'holeSize must be an integer from 1 to 90 (doughnut charts only); omit it to keep the authored hole';
}

const chartSeries = z.object({
  name: z.string().max(500),
  values: z.array(z.number()).max(1_000).describe('The numbers of the series, in the data\'s own units.'),
  color: seriesColorField,
  chartType: z.enum(['column', 'line']).optional(),
  axis: z.enum(['primary', 'secondary']).optional(),
}).catchall(z.unknown());

const chartLegendStyle = z.object({
  position: z.enum(['b', 't', 'l', 'r', 'tr', 'none']).optional(),
  overlay: z.boolean().optional(),
}).strict();

const chartDataLabelStyle = z.object({
  show: z.boolean().optional(),
  position: z.enum(['ctr', 'inBase', 'inEnd', 'outEnd', 'bestFit', 'b', 't', 'l', 'r']).optional(),
  numberFormat: z.string().min(1).max(255).optional(),
  showValue: z.boolean().optional(),
  showCategoryName: z.boolean().optional(),
  showSeriesName: z.boolean().optional(),
  showPercent: z.boolean().optional(),
  showLegendKey: z.boolean().optional(),
}).strict();

const chartAxisLabelFields = {
  labelSizePt: z.number().min(1).max(400).describe('Label size in points.').optional(),
  labelRotationDeg: z.number().min(-90).max(90).describe('Label rotation in degrees.').optional(),
  showAxisLine: z.boolean().optional(),
};

const chartCategoryAxisStyle = z.object({
  ...chartAxisLabelFields,
  title: z.string().min(1).max(1_000).optional(),
  gridlineColor: colourField().optional(),
  hidden: z.boolean().optional(),
  tickLabelPosition: z.enum(['nextTo', 'high', 'low', 'none']).optional(),
  majorGridlines: z.boolean().optional(),
}).strict();

const chartValueAxisStyle = z.object({
  ...chartAxisLabelFields,
  title: z.string().min(1).max(1_000).optional(),
  gridlineColor: colourField().optional(),
  hidden: z.boolean().optional(),
  min: z.number().finite().describe('Lower end of the axis, in the data\'s own units.').optional(),
  max: z.number().finite().describe('Upper end of the axis, in the data\'s own units.').optional(),
  numberFormat: z.string().min(1).max(255).optional(),
  majorGridlines: z.boolean().optional(),
  tickLabelPosition: z.enum(['nextTo', 'high', 'low', 'none']).optional(),
}).strict();

const chartTrendlineStyle = z.object({
  type: z.enum(['linear', 'exponential', 'logarithmic', 'movingAvg', 'polynomial', 'power', 'none']),
  seriesNumbers: z.array(z.number().int().positive('series numbers count from 1 (1 is the first series)').describe('Series number, counting from 1 in the order the series appear')).min(1).max(100).optional(),
  order: z.number().int().min(2).max(6).describe('Degree of a polynomial trendline (2 to 6).').optional(),
  period: z.number().int().min(2).max(255).describe('Points averaged by a moving-average trendline.').optional(),
  displayEquation: z.boolean().optional(),
  displayRSquared: z.boolean().optional(),
}).strict();

const chartFloatingStyle = z.object({
  horizontalAlign: z.enum(['left', 'center', 'right']).optional(),
  verticalAlign: z.enum(['top', 'middle', 'bottom']).optional(),
  behindText: z.boolean().optional(),
  wrap: z.enum(['none', 'square']).optional(),
}).strict();

const chartTitleFormat = z.object({
  sizePt: z.number().min(1).max(400).describe('Font size in points.').optional(),
  bold: z.boolean().optional(),
  color: colourField().optional(),
}).strict();

const chartSeriesStyle = z.object({
  seriesNumber: z.number().int().min(1).describe('Counted from 1'),
  points: z.array(z.object({
    pointNumber: z.number().int().min(1).describe('Counted from 1'),
    color: colourField(),
  }).strict()).min(1).max(1_000).optional(),
}).strict();

const chartAreaStyle = z.object({
  fillColor: z.string().max(16).optional().describe('Hex colour or "none"'),
  borderColor: z.string().max(16).optional().describe('Hex colour or "none"'),
}).strict();

const chartStyle = z.object({
  chartFont: z.object({
    family: z.string().min(1).max(100).optional(),
    sizePt: z.number().min(1).max(400).describe('Font size in points.').optional(),
    color: colourField().optional(),
  }).strict().optional().describe('Chart-wide font; size skips the title'),
  bars: z.object({
    gapPercent: z.number().min(0).max(500).describe('Gap between bar groups, in percent of a bar.').optional(),
    overlapPercent: z.number().min(-100).max(100).describe('Overlap of bars, in percent (negative leaves a gap).').optional(),
  }).strict().optional(),
  lines: z.object({
    widthPt: z.number().min(0.25).max(20).describe('Line width in points.').optional(),
    smooth: z.boolean().optional(),
    showMarkers: z.boolean().optional(),
  }).strict().optional(),
  chartArea: chartAreaStyle.optional(),
  plotArea: chartAreaStyle.optional(),
  titleFormat: chartTitleFormat.optional().describe('Size, bold, colour of the existing title; text stays in title'),
  series: z.array(chartSeriesStyle).min(1).max(100).optional(),
  legend: chartLegendStyle.optional(),
  dataLabels: chartDataLabelStyle.optional(),
  axes: z.object({
    category: chartCategoryAxisStyle.optional(),
    value: chartValueAxisStyle.optional(),
  }).strict().optional(),
  trendline: chartTrendlineStyle.optional(),
  floating: chartFloatingStyle.optional(),
}).strict();

const chartOp = z.object({
  action: z.literal('chart'),
  ...tracking,
  operation: z.enum(['insert', 'update', 'updateView3D']).optional(),
  target: z.string().min(1).max(256).optional(),
  // Chart types: 2D default ('column' when omitted) + opt-in 3D, enumerated
  // from the engine's single source of truth (dispatch validates the same
  // list and still carries the remedy for untyped callers).
  chartType: z.enum(SUPPORTED_CHART_2D_AND_3D_TYPES).optional(),
  holeSize: z.number().int().min(1).max(90).describe('Doughnut hole, in percent of the diameter (1 to 90).').optional(),
  removeTitle: z.literal(true).optional().describe('Update only. Removes the chart title and its text; not with title or titleFormat.'),
  allowRebuild: z.boolean().optional().describe('Update only. Allows a data change to replace a workbook ASTra did not generate, or copy a shared one. Default false: refused.'),
  removeSeries: z.array(z.union([z.string().min(1).max(500), z.number().int().min(1)])).min(1).max(100).optional().describe('Update only. Series to remove: exact name or one-based position.'),
  title: z.string().max(1_000).optional(),
  view3D: z.record(z.string(), z.unknown()).optional(),
  shape: z.string().max(32).optional(),
  categories: z.array(z.string().max(500)).max(1_000).optional(),
  series: z.array(chartSeries).max(100).optional(),
  style: chartStyle.optional(),
  position: operationInsertPosition,
  anchor: z.string().min(1).max(256).describe(ANCHOR_REF_SHORT).optional(),
  id: z.string().min(1).max(256).optional(),
  widthEmu: z.number().positive().max(100_000_000).describe('Width in EMU (914400 per inch).').optional(),
  heightEmu: z.number().positive().max(100_000_000).describe('Height in EMU (914400 per inch).').optional(),
  widthIn: z.number().optional().describe('Inches, 0.1 to 22 (or widthEmu, not both).'),
  heightIn: z.number().optional().describe('Inches, 0.1 to 22 (or heightEmu, not both).'),
  altText: z.string().max(5_000).optional().describe('Alt text; update with "" clears it.'),
  expectedVersion,
  params: nestedParams,
}).strict();

const imageOp = z.object({
  action: z.literal('image'),
  ...tracking,
  operation: z.enum(['insert', 'replace', 'resize', 'reposition', 'setWrap', 'setCaption', 'delete', 'setAltText']),
  anchor: z.string().min(1).max(256).describe(ANCHOR_REF_SHORT).optional(),
  position: operationInsertPosition,
  target: z.string().min(1).max(256).optional(),
  id: z.string().min(1).max(256).describe('insert: an id of your own for the new paragraph.').optional(),
  // insert with target 'header' or 'footer':
  pageType: z.enum(['default', 'first', 'even']).optional(),
  sectionIndex: sectionNumber.optional(),
  fileData: z.string().max(20_000_000).optional(),
  filePath: z.string().min(1).max(1024).optional(),
  sample: sampleKey,
  placeholder: placeholderKey,
  width: pageWidth,
  height: pictureHeightField,
  wrapMode: z.enum(['inline', 'square', 'tight', 'through', 'topAndBottom', 'behindText', 'inFrontOfText']).optional(),
  ...picturePlace,
  captionText: z.string().max(5_000).optional(),
  label: z.string().min(1).max(30).describe('With captionText: numbers the caption with a field, citable by this name. A table caption that begins with Figure is counted with the figures.').optional(),
  startAt: z.number().int().min(1).max(32767).describe('With label: the number this caption takes; the later captions count on from it.').optional(),
  removeFields: z.boolean().describe('As in replace: allows a change that turns a field into plain text or takes it away.').optional(),
  altText: z.string().max(5_000).optional(),
  expectedVersion,
}).strict();

const calloutOp = z.object({
  action: z.literal('callout'),
  ...tracking,
  text: z.string().min(1).max(100_000),
  anchor: z.string().min(1).max(256).describe(ANCHOR_REF_SHORT).optional(),
  id: z.string().min(1).max(256).optional(),
  title: z.string().max(1_000).optional(),
  theme: z.string().max(32).optional(),
  position: operationInsertPosition,
  expectedVersion,
  params: nestedParams,
}).strict();

const footnoteOp = z.object({
  action: z.literal('footnote'),
  ...tracking,
  operation: z.enum(['insert']).optional(),
  anchor: z.string().min(1).max(256).describe(ANCHOR_REF_SHORT),
  text: z.string().min(1).max(50_000),
  markdown: z.boolean().describe('Read text as inline Markdown (**bold**, *italic*, links) with \\(formulas\\), as a table cell does. Without it, text is written as typed.').optional(),
  id: z.string().min(1).max(256).optional(),
  offset: z.number().int().nonnegative().describe('Characters into the paragraph where the mark goes (default: its end). A formula counts as no characters.').optional(),
  label: z.string().min(1).max(30).describe('A name to cite the footnote by (field insertRef, kind fn).').optional(),
  mark: z.string().min(1).max(10).describe('Your own mark instead of the next number, such as * or †. Numbered notes do not count it.').optional(),
  startAt: z.number().int().min(1).max(32767).describe('The number that the first footnote of the document takes; the later ones count on. A setting of the whole document.').optional(),
  expectedVersion,
}).strict();

const endnoteOp = z.object({
  action: z.literal('endnote'),
  ...tracking,
  operation: z.enum(['insert']).optional(),
  anchor: z.string().min(1).max(256).describe(ANCHOR_REF_SHORT),
  text: z.string().min(1).max(50_000),
  markdown: z.boolean().describe('Read text as inline Markdown (**bold**, *italic*, links) with \\(formulas\\), as a table cell does. Without it, text is written as typed.').optional(),
  id: z.string().min(1).max(256).optional(),
  offset: z.number().int().nonnegative().describe('Characters into the paragraph where the mark goes (default: its end). A formula counts as no characters.').optional(),
  mark: z.string().min(1).max(10).describe('Your own mark instead of the next number, such as * or †.').optional(),
  startAt: z.number().int().min(1).max(32767).describe('The number that the first endnote of the document takes; the later ones count on. A setting of the whole document.').optional(),
  expectedVersion,
}).strict();

/**
 * Watermark size gate: numbers are half-points, pt-suffixed strings convert
 * via the same strict regex as body text. `0` / `"0pt"` -> `0` is accepted
 * here for uniformity with fontSizeOrSzSchema (parse returns 0 everywhere);
 * a zero-size watermark is degenerate but harmless and never corrupts — the
 * engine default path covers a missing size. `positive()` was rejected
 * because it split number-0 (fail) from string-"0pt" (pass) for the same
 * value; `nonnegative()` keeps both in agreement.
 */
const watermarkSizeSchema = z.union([z.number().finite().nonnegative().max(500), z.string().regex(FONT_SIZE_PT_REGEX)]);
const watermarkOp = z.object({
  action: z.literal('watermark'),
  ...tracking,
  text: z.string().max(500).optional(),
  color: z.string().max(16).describe('Watermark colour: 6 hex digits, optionally with #, or one of: red, green, blue, black, white, yellow, orange, gray, grey, purple. Any other value falls back to D1D5DB.').optional(),
  fontSize: watermarkSizeSchema.describe('Text size in points (default 60).').optional(),
  sz: watermarkSizeSchema.describe('Alias of fontSize: points.').optional(),
  opacity: z.number().min(0).max(1).describe('0 (clear) to 1 (solid); default 0.3.').optional(),
  rotation: z.number().describe('Degrees clockwise; default 315 (diagonal).').optional(),
  expectedVersion,
}).strict();

const pageBorderOp = z.object({
  action: z.literal('pageBorder'),
  ...tracking,
  style: z.string().max(32).optional(),
  sz: borderSizeSchema.optional(),
  fontSize: fontSizeOrSzSchema.optional(),
  color: colourField({ allowAuto: true }).optional(),
  marginOffset: z.enum(['page', 'text']).optional(),
  sectionIndex: sectionNumber.optional(),
  target: z.string().min(1).max(256).optional(),
  expectedVersion,
}).strict();

const coverPageText = z.string().max(1_000);
const coverPageParams = z.object({
  template: z.enum(['report', 'proposal']).optional(),
  title: z.string().min(1).max(1_000).optional(),
  subtitle: coverPageText.optional(),
  client: coverPageText.optional(),
  author: coverPageText.optional(),
  date: z.string().max(100).optional(),
}).strict();

const coverPageOp = z.object({
  action: z.literal('coverPage'),
  // `author` and `date` below are the text of the cover page; a tracked cover page is attributed to the session's author.
  trackChanges,
  title: z.string().min(1).max(1_000).describe('The title of the cover.'),
  template: z.enum(['report', 'proposal']).describe("The design: the cover of the report template (a band across the page, default) or of the proposal template (the accent colour at the right).").optional(),
  subtitle: coverPageText.optional(),
  client: coverPageText.describe('Who it is prepared for (the client name).').optional(),
  author: coverPageText.optional(),
  date: z.string().max(100).describe('Text such as "12 December 2026". Left out, the place stays for fill.').optional(),
  expectedVersion,
  params: coverPageParams.optional(),
}).strict();

const hyperlinkOp = z.object({
  action: z.literal('hyperlink'),
  ...tracking,
  operation: z.enum(['insert']).optional(),
  target: z.string().min(1).max(256),
  text: z.string().max(5_000).optional(),
  url: z.string().max(2_000).optional(),
  bookmarkName: z.string().max(256).optional(),
  expectedVersion,
}).strict();

const bookmarkOp = z.object({
  action: z.literal('bookmark'),
  operation: z.enum(['insert']).optional(),
  target: z.string().min(1).max(256),
  text: z.string().max(5_000).optional(),
  url: z.string().max(2_000).optional(),
  bookmarkName: z.string().max(256).optional(),
  name: z.string().max(256).optional(),
  at: z.enum(['start', 'end']).describe('Mark the start or end of the block instead of holding its text.').optional(),
  expectedVersion,
}).strict();

const commentOp = z.object({
  action: z.literal('comment'),
  operation: z.enum(['insert', 'reply', 'resolve', 'unresolve', 'delete']),
  target: z.string().min(1).max(256),
  text: z.string().min(1).max(50_000).optional(),
  author: revisionAuthor,
  date: revisionDate,
  expectedVersion,
}).strict();

const trackedChangeOp = z.object({
  action: z.literal('trackedChange'),
  operation: z.enum(['acceptAll', 'rejectAll', 'accept', 'reject', 'insert', 'delete']),
  ids: z.array(z.number().int().nonnegative()).min(1).describe('Ids of the changes, as inspect lists them.').optional(),
  target: z.string().min(1).optional(),
  text: z.string().optional(),
  occurrence: z.number().int().min(1).describe('With target: which change of the node, from 1.').optional(),
  author: revisionAuthor,
  date: revisionDate,
  expectedVersion,
}).strict();

/** The new picture of a picture place: exactly one of the three. */
const pictureValue = z.object({ filePath: z.string().min(1).max(1024).optional(), fileData: z.string().max(20_000_000).optional(), sample: z.literal('logo').optional() }).strict();

const fillOp = z.object({
  action: z.literal('fill'),
  values: z.record(z.string().min(1).max(200), z.union([z.string().max(500_000), pictureValue]))
    .refine((v) => Object.keys(v).length >= 1 && Object.keys(v).length <= 500, 'give 1 to 500 values, such as {"client":"Acme"}')
    .describe('Placeholder name to its text; a picture place takes {"filePath"} or {"fileData"}. A name is the slot, the whole label or its first words; name@<id> picks one place.'),
  all: z.boolean().describe('Fill every place a name stands for.').optional(),
  trackChanges: z.boolean().optional(),
  author: revisionAuthor,
  date: revisionDate,
}).strict();

const metadataOp = z.object({
  // E2 metadata op: 6 WRITABLE fields (below). READABLE via ast.metadata/
  // inspect is 10 (the 6 plus lastModifiedBy|revision|created|modified —
  // read-only here; revision-via-op is rejected by .strict() unknown-key).
  action: z.literal('metadata'),
  operation: z.enum(['setProperties']),
  title: z.string().max(5_000).optional(),
  creator: z.string().max(5_000).optional(),
  subject: z.string().max(5_000).optional(),
  description: z.string().max(5_000).optional(),
  keywords: z.string().max(5_000).optional(),
  category: z.string().max(5_000).optional(),
}).strict();

export {
  insertOp,
  replaceOp,
  deleteOp,
  styleOp,
  replaceOp as replaceOpSchema,
  styleOp as styleOpSchema,
};

/** Strict per-action operation schema — the `z.record(z.any())` killer. */
export const OperationSchema = z.discriminatedUnion('action', [
  insertOp,
  replaceOp,
  deleteOp,
  styleOp,
  clearFormatOp,
  moveOp,
  tableOp,
  sectionOp,
  pageSetupOp,
  namedStyleOp,
  fieldOp,
  equationOp,
  listOp,
  headerFooterOp,
  chartOp,
  imageOp,
  calloutOp,
  footnoteOp,
  endnoteOp,
  watermarkOp,
  pageBorderOp,
  coverPageOp,
  hyperlinkOp,
  bookmarkOp,
  commentOp,
  trackedChangeOp,
  metadataOp,
  fillOp,
]);

/**
 * An operation after the schema has parsed it. Use `OperationInput` for an operation that you write.
 */
export type Operation = z.infer<typeof OperationSchema>;

/**
 * An operation as you write it. `executeBatch` takes this type, so an unknown `action`, an unknown field or a missing required field is a compile error. A field that is only required for one kind of operation, such as `operation: 'addRow'` on a table, and rules that span several fields are checked when the batch runs, or earlier by `parseBatch()`.
 */
export type OperationInput = z.input<typeof OperationSchema>;

/**
 * Keys read from `params` that the operation does not declare as flat keys
 * (flat and nested are otherwise interchangeable). Everything else an operation
 * may carry inside params is derived from its own strict schema below, so a new
 * operation that reuses `nestedParams` is covered without being listed here.
 */
const NESTED_ONLY_KEYS: Readonly<Record<string, readonly string[]>> = {
  replace: ['resetStyle'],
  delete: ['trackChanges'],
};

function deriveNestedParamKeys(): Readonly<Record<string, readonly string[]>> {
  const out: Record<string, readonly string[]> = {};
  for (const option of OperationSchema.options) {
    const shape = option.shape as Record<string, unknown>;
    if (shape['params'] !== nestedParams) continue;
    const action = (shape['action'] as z.ZodLiteral<string>).value;
    const keys = Object.keys(shape).filter((key) => key !== 'action' && key !== 'params');
    out[action] = [...keys, ...(NESTED_ONLY_KEYS[action] ?? [])];
  }
  return out;
}

/** Actions that take a free-form `params` object, with the keys each may carry in it. */
export const NESTED_PARAM_KEYS = deriveNestedParamKeys();

/** Batch schema: capped operation list, sequential default true (applied by the engine). */
export const BatchOperationsSchema = z.object({
  // Keys an operation carries but does not read fail here, so every caller of this schema
  // (CLI and MCP alike) refuses them before anything is applied.
  operations: z.array(OperationSchema).min(1).max(500).superRefine((operations, ctx) => {
    operations.forEach((operation, index) => {
      const error = unknownParamsError(operation, NESTED_PARAM_KEYS);
      if (error) ctx.addIssue({ code: 'custom', path: [index], message: error.message });
    });
  }),
  sequential: z.boolean().optional(),
  /**
   * R-8: optional per-batch zip-bomb ceiling overrides (same knobs as env
   * `ASTRA_MAX_RATIO` / `ASTRA_MAX_UNCOMPRESSED_BYTES` and CLI
   * `--max-ratio` / `--max-uncompressed-bytes`; explicit CLI flags win over
   * these file values). Absent = env/default. Bounded positive so a typo
   * cannot silently disable the fail-closed ceilings.
   */
  maxRatio: z.number().finite().positive().max(1_000_000).optional(),
  maxUncompressedBytes: z.number().int().positive().max(Number.MAX_SAFE_INTEGER).optional(),
}).strict();

/**
 * The type of a batch as the schema describes it. `BatchPayload` is the type to use when you call `executeBatch`.
 */
export type BatchInput = z.infer<typeof BatchOperationsSchema>;

function formatZodIssues(issues: ReadonlyArray<{ path: ReadonlyArray<PropertyKey>; message: string; code: string }>): string {
  return issues.map((i) => `${i.path.map(String).join('.') || '(root)'}: ${i.message} [${i.code}]`).join('; ');
}

/**
 * Body-path anchor rule for insert ops. The engine appends header/footer
 * inserts in call order and never reads anchor/position there, so both stay
 * optional when the effective target is header/footer. Body inserts still
 * need an explicit anchor + position. The effective target mirrors the
 * insert path (params-nested wins on conflict); anything but an exact
 * header/footer string counts as body. Returns the issue detail or null.
 */
function insertBodyAnchorDetail(op: unknown): string | null {
  if (!op || typeof op !== 'object') return null;
  const rec = op as Record<string, unknown>;
  if (rec['action'] !== 'insert') return null;
  const params = rec['params'];
  const nestedTarget =
    params !== null && typeof params === 'object' && !Array.isArray(params)
      ? (params as Record<string, unknown>)['target']
      : undefined;
  const effectiveTarget = nestedTarget !== undefined ? nestedTarget : rec['target'];
  if (effectiveTarget === 'header' || effectiveTarget === 'footer') return null;
  const missing: string[] = [];
  if (typeof rec['anchor'] !== 'string' || (rec['anchor'] as string).length < 1) {
    missing.push("anchor: anchor is required for body inserts: a node id from inspect_document, or 'start' / 'end' for the first / last block [invalid_type]");
  }
  // With 'start' or 'end' the position is implied (before the first block, after the last), and in a cell address it is after unless given.
  const pos = rec['position'];
  const inCell = typeof rec['anchor'] === 'string' && /:r\d+c\d+(?::p\d+)?$/.test(rec['anchor']);
  if (pos !== 'before' && pos !== 'after' && anchorAliasOf(rec['anchor']) === null && !inCell) {
    missing.push("position: position is required for body inserts (or use anchor 'start' / 'end', which imply it) [invalid_type]");
  }
  return missing.length > 0 ? missing.join('; ') : null;
}

/**
 * Image insert source rule: `fileData` (inline base64) and `filePath` (file
 * inside allowedDir) are mutually exclusive, and an insert needs exactly
 * one. Both shapes stay optional on the strict schema (no refinement
 * wrappers, so `.shape` reflection keeps working); the conflict/absence is
 * enforced here and at `executeImage` entry. Returns the coded error or
 * null. Presence is truthiness (empty string counts as absent, matching the
 * executor).
 */
function imageInsertSourceError(op: unknown): Error | null {
  if (!op || typeof op !== 'object') return null;
  const rec = op as Record<string, unknown>;
  if (rec['action'] !== 'image' || rec['operation'] !== 'insert') return null;
  const hasData = typeof rec['fileData'] === 'string' && rec['fileData'].length > 0;
  const hasPath = typeof rec['filePath'] === 'string' && rec['filePath'].length > 0;
  if (rec['sample'] !== undefined) {
    return hasData || hasPath ? toError('E_VALIDATION', 'sample stands instead of filePath and fileData', 'pass exactly one of the three.') : null;
  }
  if (hasData && hasPath) {
    return toError(
      'E_VALIDATION',
      'image insert carries both fileData and filePath (mutually exclusive)',
      'pass exactly one image source: fileData with inline base64 bytes, or filePath with a file inside allowedDir'
    );
  }
  if (!hasData && !hasPath) {
    return toError(
      'E_VALIDATION',
      'image insert needs an image source (neither fileData nor filePath present)',
      'pass fileData with inline base64 image bytes, or filePath with a file inside allowedDir (batch --allowed-dir / execute_batch allowedDir)'
    );
  }
  return null;
}

/**
 * Per-series plot/axis selectors are combo-only. An update without an explicit
 * chartType may target an existing combo, so the engine re-checks against the
 * stored part; inserts and explicit non-combo updates fail here.
 */
function chartSeriesPlotFieldsError(op: unknown): Error | null {
  if (!op || typeof op !== 'object') return null;
  const rec = op as Record<string, unknown>;
  if (rec['action'] !== 'chart') return null;
  const chartType = typeof rec['chartType'] === 'string' ? rec['chartType'] : undefined;
  const isUpdate = rec['operation'] === 'update';
  if (isUpdate && chartType === undefined) return null;
  if (chartType === 'combo') return null;
  if (!Array.isArray(rec['series'])) return null;
  const index = rec['series'].findIndex((entry) => {
    if (!entry || typeof entry !== 'object') return false;
    return (entry as Record<string, unknown>)['chartType'] !== undefined
      || (entry as Record<string, unknown>)['axis'] !== undefined;
  });
  if (index < 0) return null;
  return toError(
    'E_VALIDATION',
    `chart series[${index}] carries chartType/axis outside a combo chart`,
    'omit series[].chartType and series[].axis for single-plot charts, or set chartType:"combo" with at least one column and one line series'
  );
}

/**
 * Strict single-operation validator. Returns ok:true with the parsed op or
 * throws with a remedy (never a silent fallback, never null).
 */
/**
 * `author` and `date` in `params` are checked as the top-level keys are. Most actions take `params` as an open
 * object, so the schema does not see them there; an empty author or a date such as "yesterday" would reach the file.
 */
function paramsStampError(op: unknown): string | null {
  // On a cover page and in the document properties, author and date are text of the document, not a revision stamp.
  const action = (op as { action?: unknown })?.action;
  if (action === 'coverPage' || action === 'metadata') return null;
  const params = (op as { params?: unknown })?.params;
  if (!params || typeof params !== 'object' || Array.isArray(params)) return null;
  const { author, date } = params as Record<string, unknown>;
  const checks: Array<[string, unknown, z.ZodTypeAny]> = [['author', author, revisionAuthor], ['date', date, revisionDate]];
  for (const [key, value, schema] of checks) {
    if (value === undefined) continue;
    const result = schema.safeParse(value);
    if (!result.success) return `params.${key}: ${result.error.issues[0]?.message ?? 'invalid'}`;
  }
  return null;
}

export function validateOperationStrict(op: unknown): { ok: true; operation: Operation } {
  const received =
    op !== null && typeof op === 'object' && 'action' in (op as Record<string, unknown>)
      ? String((op as Record<string, unknown>)['action'])
      : typeof op;
  const parsed = OperationSchema.safeParse(op);
  if (parsed.success) {
    const extra = insertBodyAnchorDetail(op);
    if (extra) {
      throw new Error(
        `E_VALIDATION: invalid operation (action '${received}'). ${extra}. ` +
          `Remedy: pass anchor + position ('before'|'after') for body inserts (re-read node ids via \`astra inspect\`), ` +
          `or set target:'header'/'footer' to append without an anchor.`
      );
    }
    const sourceError = imageInsertSourceError(op);
    if (sourceError) throw sourceError;
    const comboError = chartSeriesPlotFieldsError(op);
    if (comboError) throw comboError;
    const paramsError = unknownParamsError(op, NESTED_PARAM_KEYS);
    if (paramsError) throw paramsError;
    const stampError = paramsStampError(op);
    if (stampError) throw new Error(`E_VALIDATION: invalid operation (action '${received}'). ${stampError}. Remedy: give author as 1 to 128 characters and date as an ISO 8601 timestamp such as 2026-10-24T09:30:00Z.`);
    return { ok: true, operation: parsed.data };
  }
  const detail = formatZodIssues(parsed.error.issues);
  throw new Error(
    `E_VALIDATION: invalid operation (action '${received}'). ${detail}. ` +
      `Remedy: use one of insert|replace|delete|table|chart|image|style|list|namedStyle|headerFooter|field|equation|callout|comment|hyperlink|bookmark|footnote|endnote|watermark|pageBorder|pageSetup|section|coverPage|move|clearFormat|trackedChange|metadata|fill ` +
      `with its required fields (e.g. replace needs {action:'replace',target,text}; insert needs {action:'insert',type,anchor,position}). ` +
      `Re-read node ids via \`astra inspect\` and retry.`
  );
}

/**
 * Strict batch validator. Returns ok:true with parsed ops or throws with remedy.
 */
export function validateOperationsStrict(ops: unknown): { ok: true; operations: Operation[] } {
  if (!Array.isArray(ops) || ops.length === 0) {
    throw new Error(
      `E_VALIDATION: "operations" must be a non-empty array (got ${Array.isArray(ops) ? 'empty array' : typeof ops}). ` +
        `Remedy: pass { operations: [{ action: 'replace', target: '<nodeId>', text: '...' }], sequential: true }. ` +
        `Single edit = 1-item batch.`
    );
  }
  const failures: string[] = [];
  const issues: z.core.$ZodIssue[] = [];
  const parsedOps: Operation[] = [];
  for (let i = 0; i < ops.length; i++) {
    const parsed = OperationSchema.safeParse(ops[i]);
    if (!parsed.success) {
      issues.push(...parsed.error.issues.map((issue) => ({ ...issue, path: ['operations', i, ...issue.path] })));
      failures.push(`operations[${i}]: ${formatZodIssues(parsed.error.issues)}`);
      continue;
    }
    const extra = insertBodyAnchorDetail(ops[i]);
    if (extra) {
      failures.push(`operations[${i}]: ${extra}`);
      continue;
    }
    const laterError =
      imageInsertSourceError(ops[i]) ?? chartSeriesPlotFieldsError(ops[i]) ?? unknownParamsError(ops[i], NESTED_PARAM_KEYS);
    if (laterError) {
      failures.push(`operations[${i}]: ${laterError.message}`);
      continue;
    }
    parsedOps.push(parsed.data);
  }
  if (failures.length > 0) {
    // The schema issues go with the error, for a caller that can say what to write instead.
    throw Object.assign(new Error(
      `E_VALIDATION: ${failures.length} invalid operation(s). ${failures.slice(0, 3).join(' | ')}${failures.length > 3 ? ` | …+${failures.length - 3} more` : ''}. ` +
        `Remedy: fix the listed operations and retry the batch.`
    ), { issues });
  }
  return { ok: true, operations: parsedOps };
}

/** One problem found by `parseBatch()`. `operationIndex` is set when the problem belongs to one operation. */
export interface BatchParseIssue {
  /** Index into `operations`, when the problem is in one operation. */
  operationIndex?: number;
  /** Where the problem is, for example `operations.2.target` or `(root)`. */
  path: string;
  message: string;
}

/**
 * A batch that passed `parseBatch()`: typed operations and the options of the batch.
 */
export interface ParsedBatch {
  operations: OperationInput[];
  sequential?: boolean;
  /** Limits on how far a package may expand when it is read: the largest ratio, and the largest size in bytes. They mean the same as the command-line flags. */
  maxRatio?: number;
  maxUncompressedBytes?: number;
  /** Folder that image `filePath` operations may read from. */
  allowedDir?: string;
}

const ParseBatchEnvelope = BatchOperationsSchema.extend({ allowedDir: z.string().min(1).optional() });

/**
 * Parses a batch that arrives as data (JSON from a file, a request or a model) into a typed batch,
 * or lists what is wrong with it. Nothing is applied and nothing throws for bad input.
 *
 * Accepts `{ operations: [...], sequential?, maxRatio?, maxUncompressedBytes?, allowedDir? }`
 * or a bare array of operations. It checks the envelope, every operation against its schema, and the rules that
 * span fields (body inserts need an anchor and position, an image insert needs one source, a combo chart needs
 * plot fields, unknown keys inside `params`). Each issue carries the operation index.
 */
export function parseBatch(input: unknown): { ok: true; batch: ParsedBatch } | { ok: false; errors: BatchParseIssue[] } {
  const envelope = Array.isArray(input) ? { operations: input } : input;
  if (envelope === null || typeof envelope !== 'object') {
    return { ok: false, errors: [{ path: '(root)', message: `expected an object with "operations" or an array of operations, got ${envelope === null ? 'null' : typeof envelope}` }] };
  }
  const parsed = ParseBatchEnvelope.safeParse(envelope);
  const errors: BatchParseIssue[] = [];
  if (!parsed.success) {
    for (const issue of parsed.error.issues) {
      const path = issue.path.map(String).join('.') || '(root)';
      const index = issue.path[0] === 'operations' && typeof issue.path[1] === 'number' ? issue.path[1] : undefined;
      errors.push({ ...(index !== undefined ? { operationIndex: index } : {}), path, message: issue.message });
    }
    return { ok: false, errors };
  }
  const raw = (envelope as { operations: unknown[] }).operations;
  raw.forEach((op, index) => {
    const detail =
      insertBodyAnchorDetail(op) ??
      imageInsertSourceError(op)?.message ??
      chartSeriesPlotFieldsError(op)?.message;
    if (detail) errors.push({ operationIndex: index, path: `operations.${index}`, message: detail });
  });
  if (errors.length > 0) return { ok: false, errors };
  return { ok: true, batch: parsed.data as ParsedBatch };
}
