import type { Operation } from '../../operation-schema';
import type { Recipe } from './run';
import { proposalCover } from './covers';

const ROWS = [1, 2] as const;

/** The proposal: the paper is one table, white with the title at the left and the accent colour at the right with the logo and the details, then contents and the body. */
export const proposal: Recipe = (context) => {
  const cover = proposalCover(context, { blank: context.blank });
  const paragraph = (id: string, text: string, styleName: string, more: Record<string, unknown> = {}): Operation[] => [
    { action: 'insert', type: 'paragraph', anchor: 'end', text, id, ...more } as Operation,
    { action: 'namedStyle', operation: 'apply', styleName, target: id } as Operation,
  ];
  const hint = (id: string, text: string, styleName: string): Operation[] => paragraph(id, text, styleName, { placeholder: { name: id } });
  const cell = (target: string, properties: Record<string, unknown>, more: Record<string, unknown> = {}): Operation => ({ action: 'style', target, properties, ...more }) as Operation;
  return [
    ...cover.open,
    ...cover.draw,
    ...cover.close,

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

    { action: 'insert', type: 'pageBreak', anchor: 'summary', position: 'before', id: 'contents_break' },
    { action: 'pageSetup', sectionIndex: 2, pageNumberStart: 1 },
    { action: 'headerFooter', operation: 'set', targetType: 'header', sectionIndex: 2, text: '{title}' },
    { action: 'headerFooter', operation: 'set', targetType: 'footer', sectionIndex: 2, text: '\tPage {page} of {pages}' },
    ...cover.bleed,
    // The contents, from the headings above and after the page numbering is set. Compose builds it again from the headings that it writes.
    { action: 'field', operation: 'insertTOC', anchor: 'contents_break', position: 'before', title: 'Contents', levels: 3 },
  ] as Operation[];
};
