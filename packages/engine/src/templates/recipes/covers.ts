import type { Operation } from '../../operation-schema';
import type { RecipeContext } from './run';

/**
 * The cover designs: what a template draws on its first page, and what `coverPage` draws before the first paragraph of any document. Each is given in
 * four parts, so that a recipe, which starts on a blank document, and `coverPage`, which starts on a document that has content, share the drawing:
 * `open` makes the section of the cover and gives it no margins, `draw` draws it, `close` ends it (a recipe only: `coverPage` ended it in `open`), and
 * `bleed` is run last, when the body section has its own header and footer, so that Word keeps the edge of the paper free on the cover too.
 */
export interface CoverOperations {
  open: Operation[];
  draw: Operation[];
  close: Operation[];
  bleed: Operation[];
}

/** The designs that have a cover page. */
export const COVER_DESIGNS = ['report', 'proposal'] as const;
export type CoverDesign = (typeof COVER_DESIGNS)[number];

/** The names of the places on each cover, for `coverPage`: the name that a value is filled by, in the order of the cover. */
export const COVER_PLACES: Readonly<Record<CoverDesign, Readonly<{ title: string; subtitle: string; client: string; author: string; date: string }>>> = {
  report: { title: 'title', subtitle: 'subtitle', client: 'client', author: 'author', date: 'date' },
  proposal: { title: 'title', subtitle: 'subtitle', client: 'client_name', author: 'author', date: 'date' },
};

/** Every place a cover makes, with the logo: a document that has one of these names already cannot take the cover, because a name stands for one place. */
export const COVER_SLOTS: Readonly<Record<CoverDesign, readonly string[]>> = {
  report: ['title', 'subtitle', 'client', 'author', 'date', 'logo'],
  proposal: ['title', 'subtitle', 'client_name', 'client_contact', 'client_address', 'author', 'date', 'valid_until', 'logo'],
};

const NO_MARGINS = { top: 0, bottom: 0, left: 0, right: 0, header: 0, footer: 0, gutter: 0 };
const points = (twips: number): string => `${twips / 20}pt`;
const bodyMargins = (page: RecipeContext['page']): Record<string, string> => ({ top: points(page.top), bottom: points(page.bottom), left: points(page.left), right: points(page.right), header: points(page.header), footer: points(page.footer), gutter: points(page.gutter ?? 0) });

/** How a cover is placed: on the blank document of a recipe (`blank` is its only paragraph), or before the content of a document that has some. */
export type CoverPlacement = { blank: string } | { existing: true };

const REPORT_ROWS = [['[Client or audience]', 'Prepared for', 'client'], ['[Author or team]', 'Prepared by', 'author'], ['[Date]', 'Date', 'date']] as const;

/** The report: a full-width band with the logo, title and subtitle, and three details below it. */
export function reportCover({ theme, page }: RecipeContext, placement: CoverPlacement): CoverOperations {
  const margin = page.left + (page.gutter ?? 0);
  const textWidth = page.width - page.left - page.right - (page.gutter ?? 0);
  const gap = 'blank' in placement ? placement.blank : 'cover_gap';
  const open: Operation[] = 'blank' in placement
    ? [
    // The band is the width of the paper, so the cover has no margins: the whole document has none until the body section gets its own.
    { action: 'pageSetup', margins: { top: 0, bottom: 0, left: 0, right: 0, header: 0, footer: 0, gutter: 0 } },
      ]
    : [
        { action: 'insert', type: 'sectionBreak', anchor: 'start', breakType: 'nextPage', id: 'cover_end' },
        { action: 'pageSetup', sectionIndex: 1, margins: NO_MARGINS },
        { action: 'insert', type: 'paragraph', anchor: 'cover_end', position: 'before', text: '', id: gap },
      ] as Operation[];
  const draw = [
    { action: 'insert', type: 'table', anchor: 'start', id: 'band', width: 'page', borders: 'none', rows: [[''], [['[Report title]', '[Subtitle: one line that says what the report covers]']]] },
    { action: 'table', operation: 'setCellShading', target: 'band', rowIndex: 1, colIndex: 1, fill: theme.colors.accent },
    { action: 'table', operation: 'setCellShading', target: 'band', rowIndex: 2, colIndex: 1, fill: theme.colors.accent },
    { action: 'table', operation: 'setRowHeight', target: 'band', rowIndex: 1, height: 2200, rule: 'exact' },
    { action: 'table', operation: 'setRowHeight', target: 'band', rowIndex: 2, height: 4400, rule: 'exact' },
    { action: 'table', operation: 'setVerticalAlign', target: 'band', rowIndex: 1, colIndex: 1, vAlign: 'center' },
    { action: 'table', operation: 'setVerticalAlign', target: 'band', rowIndex: 2, colIndex: 1, vAlign: 'bottom' },
    { action: 'image', operation: 'insert', anchor: 'band:r1c1', sample: 'logo' },
    { action: 'style', target: 'band:r1c1', properties: { alignment: 'left', indentLeft: margin, spacingBefore: 0, spacingAfter: 0 } },
    { action: 'namedStyle', operation: 'apply', styleName: 'DocumentTitle', target: 'band:r2c1:p1' },
    { action: 'namedStyle', operation: 'apply', styleName: 'Subtitle', target: 'band:r2c1:p2' },
    { action: 'style', target: 'band:r2c1:p1', properties: { color: 'FFFFFF', indentLeft: margin, indentRight: margin, spacingBefore: 0, spacingAfter: '4pt' }, placeholder: { name: 'title' } },
    { action: 'style', target: 'band:r2c1:p2', properties: { color: 'FFFFFF', indentLeft: margin, indentRight: margin, spacingBefore: 0, spacingAfter: '28pt' }, placeholder: { name: 'subtitle' } },
    // The empty paragraph of the blank document is the gap under the band.
    { action: 'style', target: gap, properties: { spacingBefore: '120pt', spacingAfter: 0, fontSize: '4pt' } },
    { action: 'insert', type: 'table', anchor: gap, position: 'after', id: 'details', width: points(textWidth), widths: ['33%', '33%', '34%'], borders: 'none', rows: [REPORT_ROWS.map(([, label]) => label), REPORT_ROWS.map(([value]) => value)] },
    { action: 'table', operation: 'setTableAlignment', target: 'details', align: 'center' },
    ...[1, 2, 3].flatMap((col): Operation[] => [
      { action: 'namedStyle', operation: 'apply', styleName: 'CoverLabel', target: `details:r1c${col}` },
      { action: 'namedStyle', operation: 'apply', styleName: 'CoverValue', target: `details:r2c${col}` },
      { action: 'style', target: `details:r2c${col}`, placeholder: { name: REPORT_ROWS[col - 1][2] } },
    ]),
  ] as Operation[];
  const close: Operation[] = 'blank' in placement
    ? [
    { action: 'insert', type: 'sectionBreak', anchor: 'end', breakType: 'nextPage' },
    {
      action: 'pageSetup',
      sectionIndex: 2,
      margins: { top: points(page.top), bottom: points(page.bottom), left: points(page.left), right: points(page.right), header: points(page.header), footer: points(page.footer), gutter: points(page.gutter ?? 0) },
    },
      ] as Operation[]
    : [];
  return { open, draw, close, bleed: [{ action: 'pageSetup', sectionIndex: 1, bleed: true }] as Operation[] };
}

const PROPOSAL_PREPARED_FOR = [
  ['[Client name]', 'client_name'],
  ['[Contact person]', 'client_contact'],
  ['[Client address]', 'client_address'],
] as const;
const PROPOSAL_DETAILS = [
  ['Prepared by', '[Author or team]', 'author'],
  ['Date', '[Date]', 'date'],
  ['Valid until', '[Date]', 'valid_until'],
] as const;

/** The proposal: the paper is one table, white with the title at the left and the accent colour at the right with the logo and the details. */
export function proposalCover({ theme, page }: RecipeContext, placement: CoverPlacement): CoverOperations {
  const leftIndent = Math.round(page.width * 0.098);
  const rightIndent = Math.round(page.width * 0.04);
  const detailsIndent = Math.round(page.width * 0.049);
  const cell = (target: string, properties: Record<string, unknown>, more: Record<string, unknown> = {}): Operation => ({ action: 'style', target, properties, ...more }) as Operation;
  const left = (n: number): string => `cover:r1c1:p${n}`;
  const right = (n: number): string => `cover:r1c2:p${n}`;
  const box = { borderBox: { style: 'single', sz: 4, space: 12, color: theme.colors.accentSoft }, fill: theme.colors.accentSoft };
  const shrink = (id: string): Operation => ({ action: 'style', target: id, properties: { spacingBefore: 0, spacingAfter: 0, fontSize: '1pt' } }) as Operation;
  const open: Operation[] = 'blank' in placement
    ? [
    { action: 'pageSetup', margins: { top: 0, bottom: 0, left: 0, right: 0, header: 0, footer: 0, gutter: 0 } },
      ]
    : [
        { action: 'insert', type: 'sectionBreak', anchor: 'start', breakType: 'nextPage', id: 'cover_end' },
        { action: 'pageSetup', sectionIndex: 1, margins: NO_MARGINS },
      ] as Operation[];
  const draw = [
    {
      action: 'insert', type: 'table', anchor: 'start', id: 'cover', width: 'page', widths: ['65%', '35%'], borders: 'none',
      rows: [[
        ['PROPOSAL', '[Proposal title]', '[Subtitle: one line that says what this covers]', '', 'Prepared for', ...PROPOSAL_PREPARED_FOR.map(([text]) => text)],
        PROPOSAL_DETAILS.flatMap(([label, value]) => [label, value]),
      ]],
    },
    { action: 'table', operation: 'setRowHeight', target: 'cover', rowIndex: 1, height: page.height - 120, rule: 'exact' },
    { action: 'table', operation: 'setCellShading', target: 'cover', rowIndex: 1, colIndex: 2, fill: theme.colors.accent },

    // The left side: the word, the title and subtitle, and who the proposal is for in a box of the soft colour.
    { action: 'namedStyle', operation: 'apply', styleName: 'CoverLabel', target: left(1) },
    { action: 'namedStyle', operation: 'apply', styleName: 'DocumentTitle', target: left(2) },
    { action: 'namedStyle', operation: 'apply', styleName: 'Subtitle', target: left(3) },
    cell(left(1), { indentLeft: leftIndent, indentRight: rightIndent, spacingBefore: points(Math.round(page.height * 0.22)), spacingAfter: '12pt', color: theme.colors.accent, letterSpacing: '4pt' }),
    cell(left(2), { indentLeft: leftIndent, indentRight: rightIndent, spacingBefore: 0, spacingAfter: '6pt' }, { placeholder: { name: 'title' } }),
    cell(left(3), { indentLeft: leftIndent, indentRight: rightIndent, spacingBefore: 0, spacingAfter: 0 }, { placeholder: { name: 'subtitle' } }),
    cell(left(4), { spacingBefore: points(Math.round(page.height * 0.19)), spacingAfter: 0, fontSize: '4pt' }),
    { action: 'namedStyle', operation: 'apply', styleName: 'CoverLabel', target: left(5) },
    cell(left(5), { ...box, indentLeft: leftIndent + 240, indentRight: Math.round(page.width * 0.2), spacingBefore: 0, spacingAfter: '2pt' }),
    ...PROPOSAL_PREPARED_FOR.flatMap(([, name], i): Operation[] => [
      { action: 'namedStyle', operation: 'apply', styleName: 'CoverValue', target: left(6 + i) } as Operation,
      cell(left(6 + i), { ...box, indentLeft: leftIndent + 240, indentRight: Math.round(page.width * 0.2), spacingBefore: 0, spacingAfter: '2pt' }, { placeholder: { name } }),
    ]),

    // The right side: the logo at the top and the details at the bottom, white on the accent colour.
    { action: 'image', operation: 'insert', anchor: right(1), position: 'before', sample: 'logo' },
    cell(right(1), { alignment: 'left', indentLeft: detailsIndent, spacingBefore: points(Math.round(page.height * 0.063)), spacingAfter: 0 }),
    ...PROPOSAL_DETAILS.flatMap(([, , name], i): Operation[] => [
      { action: 'namedStyle', operation: 'apply', styleName: 'CoverLabel', target: right(2 + i * 2) } as Operation,
      { action: 'namedStyle', operation: 'apply', styleName: 'CoverValue', target: right(3 + i * 2) } as Operation,
      cell(right(2 + i * 2), { color: 'FFFFFF', indentLeft: detailsIndent, spacingBefore: i === 0 ? points(Math.round(page.height * 0.5)) : '10pt', spacingAfter: '2pt' }),
      cell(right(3 + i * 2), { color: 'FFFFFF', indentLeft: detailsIndent, spacingBefore: 0, spacingAfter: 0 }, { placeholder: { name } }),
    ]),
    // What follows the table must be small enough to stay on the cover's page.
    ...('blank' in placement ? [] : [shrink('cover_end')]),
  ] as Operation[];
  const close: Operation[] = 'blank' in placement
    ? [
        { action: 'insert', type: 'sectionBreak', anchor: 'end', breakType: 'nextPage', id: 'cover_end' },
        { action: 'delete', target: placement.blank },
        shrink('cover_end'),
        { action: 'pageSetup', sectionIndex: 2, margins: bodyMargins(page) },
      ] as Operation[]
    : [];
  return { open, draw, close, bleed: [{ action: 'pageSetup', sectionIndex: 1, bleed: true }] as Operation[] };
}
