import type { Operation } from '../../operation-schema';
import type { Recipe } from './run';
import { reportCover } from './covers';

/** The report: a full-width band with the logo, title and subtitle, three details below it, then contents and the body. */
export const report: Recipe = (context) => {
  const cover = reportCover(context, { blank: context.blank });
  const paragraph = (id: string, text: string, styleName: string, more: Record<string, unknown> = {}): Operation[] => [
    { action: 'insert', type: 'paragraph', anchor: 'end', text, id, ...more } as Operation,
    { action: 'namedStyle', operation: 'apply', styleName, target: id } as Operation,
  ];
  const hint = (id: string, text: string, styleName: string): Operation[] => paragraph(id, text, styleName, { placeholder: { name: id } });
  return [
    ...cover.open,
    ...cover.draw,
    ...cover.close,

    ...paragraph('summary', 'Executive summary', 'Heading1'),
    { action: 'bookmark', target: 'summary', name: 'astra_body_start', at: 'start' },
    ...hint('summary_text', '[Summarise the purpose, the main findings and the recommendation in a few sentences.]', 'BodyText'),
    ...paragraph('background', 'Background', 'Heading1'),
    ...hint('background_text', '[Describe the context, scope and sources the report draws on.]', 'BodyText'),
    ...paragraph('findings', 'Findings', 'Heading1'),
    ...hint('finding_one', '[Finding one]', 'Heading2'),
    ...hint('finding_text', '[Explain the finding and the evidence for it.]', 'BodyText'),
    ...paragraph('caption', 'Table 1. [Table title]', 'Caption'),
    { action: 'style', target: 'caption', match: '[Table title]', placeholder: { name: 'table_title' } },
    { action: 'insert', type: 'table', anchor: 'end', id: 'findings_table', tableStyle: 'AstraTable', headers: ['[Column]', '[Column]', '[Column]'], rows: [['[Value]', '[Value]', '[Value]']] },
    { action: 'table', operation: 'setCantSplit', target: 'findings_table' },
    ...[1, 2, 3].flatMap((col): Operation[] => [
      { action: 'style', target: `findings_table:r1c${col}`, placeholder: { name: `column_${col}` } },
      { action: 'style', target: `findings_table:r2c${col}`, placeholder: { name: `value_${col}` } },
    ]),
    ...hint('key_point', '[Key point the reader must not miss.]', 'Callout'),
    ...paragraph('recommendations', 'Recommendations', 'Heading1'),
    ...hint('recommendation_1', '[First recommendation]', 'ListNumber'),
    ...hint('recommendation_2', '[Second recommendation]', 'ListNumber'),
    ...hint('recommendation_3', '[Third recommendation]', 'ListNumber'),
    ...paragraph('appendix', 'Appendix', 'Heading1'),
    ...hint('appendix_text', '[Supporting material, data tables and sources.]', 'BodyText'),
    { action: 'bookmark', target: 'appendix_text', name: 'astra_body_end', at: 'end' },

    { action: 'insert', type: 'pageBreak', anchor: 'summary', position: 'before', id: 'contents_break' },
    { action: 'pageSetup', sectionIndex: 2, pageNumberStart: 1 },
    { action: 'headerFooter', operation: 'set', targetType: 'header', sectionIndex: 2, text: '{title}' },
    { action: 'headerFooter', operation: 'set', targetType: 'footer', sectionIndex: 2, text: '\tPage {page} of {pages}' },
    // Last, so that the body section above has its own header and footer and the cover keeps the edge of the paper free in Word too.
    ...cover.bleed,
    // The contents, from the headings above and after the page numbering is set. Compose builds it again from the headings that it writes.
    { action: 'field', operation: 'insertTOC', anchor: 'contents_break', position: 'before', title: 'Contents', levels: 3 },
  ] as Operation[];
};
