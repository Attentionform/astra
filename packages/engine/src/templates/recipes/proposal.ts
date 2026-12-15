import type { Operation } from '../../operation-schema';
import type { Recipe } from './run';

const PREPARED_FOR = [
  ['[Client name]', 'client_name'],
  ['[Contact person]', 'client_contact'],
  ['[Client address]', 'client_address'],
] as const;
const DETAILS = [
  ['Prepared by', '[Author or team]', 'author'],
  ['Date', '[Date]', 'date'],
  ['Valid until', '[Date]', 'valid_until'],
] as const;
const ROWS = [1, 2] as const;

/** The proposal: the paper is one table, white with the title at the left and the accent colour at the right with the logo and the details, then contents and the body. */
export const proposal: Recipe = ({ theme, page, blank }) => {
  const points = (twips: number): string => `${twips / 20}pt`;
  const leftIndent = Math.round(page.width * 0.098);
  const rightIndent = Math.round(page.width * 0.04);
  const detailsIndent = Math.round(page.width * 0.049);
  const paragraph = (id: string, text: string, styleName: string, more: Record<string, unknown> = {}): Operation[] => [
    { action: 'insert', type: 'paragraph', anchor: 'end', text, id, ...more } as Operation,
    { action: 'namedStyle', operation: 'apply', styleName, target: id } as Operation,
  ];
  const hint = (id: string, text: string, styleName: string): Operation[] => paragraph(id, text, styleName, { placeholder: { name: id } });
  const cell = (target: string, properties: Record<string, unknown>, more: Record<string, unknown> = {}): Operation => ({ action: 'style', target, properties, ...more }) as Operation;
  const left = (n: number): string => `cover:r1c1:p${n}`;
  const right = (n: number): string => `cover:r1c2:p${n}`;
  const box = { borderBox: { style: 'single', sz: 4, space: 12, color: theme.colors.accentSoft }, fill: theme.colors.accentSoft };
  const shrink = (id: string): Operation => ({ action: 'style', target: id, properties: { spacingBefore: 0, spacingAfter: 0, fontSize: '1pt' } }) as Operation;
  return [
    // The cover reaches the edge of the paper on all four sides, so the whole document has no margins until the body section gets its own.
    { action: 'pageSetup', margins: { top: 0, bottom: 0, left: 0, right: 0, header: 0, footer: 0, gutter: 0 } },
    {
      action: 'insert', type: 'table', anchor: 'start', id: 'cover', width: 'page', widths: ['65%', '35%'], borders: 'none',
      rows: [[
        ['PROPOSAL', '[Proposal title]', '[Subtitle: one line that says what this covers]', '', 'Prepared for', ...PREPARED_FOR.map(([text]) => text)],
        DETAILS.flatMap(([label, value]) => [label, value]),
      ]],
    },
    { action: 'table', operation: 'setRowHeight', target: 'cover', rowIndex: 1, height: page.height - 120, rule: 'exact' },
    { action: 'table', operation: 'setCellShading', target: 'cover', rowIndex: 1, colIndex: 2, fill: theme.colors.accent },

    // The left side: the word, the title and subtitle, and who the proposal is for in a box of the soft colour.
    { action: 'namedStyle', operation: 'apply', styleName: 'CoverLabel', target: left(1) },
    { action: 'namedStyle', operation: 'apply', styleName: 'Title', target: left(2) },
    { action: 'namedStyle', operation: 'apply', styleName: 'Subtitle', target: left(3) },
    cell(left(1), { indentLeft: leftIndent, indentRight: rightIndent, spacingBefore: points(Math.round(page.height * 0.22)), spacingAfter: '12pt', color: theme.colors.accent, letterSpacing: '4pt' }),
    cell(left(2), { indentLeft: leftIndent, indentRight: rightIndent, spacingBefore: 0, spacingAfter: '6pt' }, { placeholder: { name: 'title' } }),
    cell(left(3), { indentLeft: leftIndent, indentRight: rightIndent, spacingBefore: 0, spacingAfter: 0 }, { placeholder: { name: 'subtitle' } }),
    cell(left(4), { spacingBefore: points(Math.round(page.height * 0.19)), spacingAfter: 0, fontSize: '4pt' }),
    { action: 'namedStyle', operation: 'apply', styleName: 'CoverLabel', target: left(5) },
    cell(left(5), { ...box, indentLeft: leftIndent + 240, indentRight: Math.round(page.width * 0.2), spacingBefore: 0, spacingAfter: '2pt' }),
    ...PREPARED_FOR.flatMap(([, name], i): Operation[] => [
      { action: 'namedStyle', operation: 'apply', styleName: 'CoverValue', target: left(6 + i) } as Operation,
      cell(left(6 + i), { ...box, indentLeft: leftIndent + 240, indentRight: Math.round(page.width * 0.2), spacingBefore: 0, spacingAfter: '2pt' }, { placeholder: { name } }),
    ]),

    // The right side: the logo at the top and the details at the bottom, white on the accent colour.
    { action: 'image', operation: 'insert', anchor: right(1), position: 'before', sample: 'logo' },
    cell(right(1), { alignment: 'left', indentLeft: detailsIndent, spacingBefore: points(Math.round(page.height * 0.063)), spacingAfter: 0 }),
    ...DETAILS.flatMap(([, , name], i): Operation[] => [
      { action: 'namedStyle', operation: 'apply', styleName: 'CoverLabel', target: right(2 + i * 2) } as Operation,
      { action: 'namedStyle', operation: 'apply', styleName: 'CoverValue', target: right(3 + i * 2) } as Operation,
      cell(right(2 + i * 2), { color: theme.colors.accentSoft, indentLeft: detailsIndent, spacingBefore: i === 0 ? points(Math.round(page.height * 0.5)) : '10pt', spacingAfter: '2pt' }),
      cell(right(3 + i * 2), { color: 'FFFFFF', indentLeft: detailsIndent, spacingBefore: 0, spacingAfter: 0 }, { placeholder: { name } }),
    ]),

    // What follows the table must be small enough to stay on the cover's page.
    { action: 'insert', type: 'sectionBreak', anchor: 'end', breakType: 'nextPage', id: 'cover_end' },
    { action: 'delete', target: blank },
    shrink('cover_end'),
    {
      action: 'pageSetup',
      sectionIndex: 2,
      margins: { top: points(page.top), bottom: points(page.bottom), left: points(page.left), right: points(page.right), header: points(page.header), footer: points(page.footer), gutter: points(page.gutter ?? 0) },
    },

    ...paragraph('summary', 'Summary', 'Heading1'),
    { action: 'bookmark', target: 'summary', name: 'astra_body_start', at: 'start' },
    ...hint('summary_text', '[Say what you propose, for whom, and the outcome the client gets.]', 'BodyText'),
    ...paragraph('problem', 'Problem and objectives', 'Heading1'),
    ...hint('problem_text', '[Describe the problem in the client’s terms and the objectives of the work.]', 'BodyText'),
    ...paragraph('approach', 'Approach', 'Heading1'),
    ...hint('approach_text', '[Explain how you will do the work and why this approach fits.]', 'BodyText'),
    ...paragraph('timeline_heading', 'Timeline', 'Heading1'),
    {
      action: 'insert', type: 'table', anchor: 'end', id: 'timeline', tableStyle: 'AstraTable', widths: ['26%', '53%', '21%'],
      headers: ['Phase', 'Deliverable', 'Date'], rows: ROWS.map(() => ['[Phase]', '[Deliverable]', '[Date]']),
    },
    { action: 'table', operation: 'setCantSplit', target: 'timeline' },
    cell('timeline:r1c3', { alignment: 'right' }),
    ...ROWS.flatMap((row) => (['phase', 'deliverable', 'date'] as const).map((name, c): Operation => cell(`timeline:r${row + 1}c${c + 1}`, c === 2 ? { alignment: 'right' } : {}, { placeholder: { name: `${name}_${row}` } }))),
    ...paragraph('pricing_heading', 'Pricing', 'Heading1'),
    {
      action: 'insert', type: 'table', anchor: 'end', id: 'pricing', tableStyle: 'AstraTable', widths: ['79%', '21%'],
      headers: ['Item', 'Amount'], rows: [['[Item]', '[Amount]'], ['Total', '[Amount]']],
    },
    { action: 'table', operation: 'setCantSplit', target: 'pricing' },
    cell('pricing:r1c2', { alignment: 'right' }),
    cell('pricing:r2c1', {}, { placeholder: { name: 'item_1' } }),
    cell('pricing:r2c2', { alignment: 'right' }, { placeholder: { name: 'amount_1' } }),
    cell('pricing:r3c1', { bold: true }),
    cell('pricing:r3c2', { alignment: 'right', bold: true }, { placeholder: { name: 'total' } }),
    ...paragraph('terms_heading', 'Terms', 'Heading1'),
    ...hint('terms_text', '[Payment terms, validity of this proposal and any assumptions.]', 'BodyText'),
    { action: 'bookmark', target: 'terms_text', name: 'astra_body_end', at: 'end' },
    ...paragraph('acceptance', 'Acceptance', 'Heading1'),
    {
      action: 'insert', type: 'table', anchor: 'end', id: 'signatures', tableStyle: 'AstraTableGrid', widths: ['50%', '50%'],
      rows: [['For the client', 'For the provider'], [['[Name]', '[Signature]', '[Date]'], ['[Name]', '[Signature]', '[Date]']]],
    },
    ...(['client', 'provider'] as const).flatMap((who, i): Operation[] => [
      { action: 'namedStyle', operation: 'apply', styleName: 'CoverLabel', target: `signatures:r1c${i + 1}` } as Operation,
      ...(['signer', 'signature', 'signed_date'] as const).map((name, j): Operation => cell(`signatures:r2c${i + 1}:p${j + 1}`, { spacingBefore: j === 0 ? 0 : '14pt', spacingAfter: 0 }, { placeholder: { name: `${who}_${name}` } })),
    ]),

    { action: 'field', operation: 'insertTOC', anchor: 'summary', position: 'before', title: 'Contents', levels: 3, placeholderText: 'Right-click and choose Update Field to build the contents.' },
    { action: 'insert', type: 'pageBreak', anchor: 'summary', position: 'before' },
    { action: 'pageSetup', sectionIndex: 2, pageNumberStart: 1 },
    { action: 'headerFooter', operation: 'set', targetType: 'header', sectionIndex: 2, text: '{title}' },
    { action: 'headerFooter', operation: 'set', targetType: 'footer', sectionIndex: 2, text: '\tPage {page} of {pages}' },
    { action: 'pageSetup', sectionIndex: 1, bleed: true },
  ] as Operation[];
};
