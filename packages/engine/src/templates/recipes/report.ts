import type { Operation } from '../../operation-schema';
import type { Recipe } from './run';

const COVER_ROWS = [['[Client or audience]', 'Prepared for', 'client'], ['[Author or team]', 'Prepared by', 'author'], ['[Date]', 'Date', 'date']] as const;

/** The report: a full-width band with the logo, title and subtitle, three details below it, then contents and the body. */
export const report: Recipe = ({ theme, page, blank }) => {
  const margin = page.left + (page.gutter ?? 0);
  const points = (twips: number): string => `${twips / 20}pt`;
  const textWidth = page.width - page.left - page.right - (page.gutter ?? 0);
  const paragraph = (id: string, text: string, styleName: string, more: Record<string, unknown> = {}): Operation[] => [
    { action: 'insert', type: 'paragraph', anchor: 'end', text, id, ...more } as Operation,
    { action: 'namedStyle', operation: 'apply', styleName, target: id } as Operation,
  ];
  const hint = (id: string, text: string, styleName: string): Operation[] => paragraph(id, text, styleName, { placeholder: { name: id } });
  return [
    // The band is the width of the paper, so the cover has no margins: the whole document has none until the body section gets its own.
    { action: 'pageSetup', margins: { top: 0, bottom: 0, left: 0, right: 0, header: 0, footer: 0, gutter: 0 } },
    { action: 'insert', type: 'table', anchor: 'start', id: 'band', width: 'page', borders: 'none', rows: [[''], [['[Report title]', '[Subtitle: one line that says what the report covers]']]] },
    { action: 'table', operation: 'setCellShading', target: 'band', rowIndex: 1, colIndex: 1, fill: theme.colors.accent },
    { action: 'table', operation: 'setCellShading', target: 'band', rowIndex: 2, colIndex: 1, fill: theme.colors.accent },
    { action: 'table', operation: 'setRowHeight', target: 'band', rowIndex: 1, height: 2200, rule: 'exact' },
    { action: 'table', operation: 'setRowHeight', target: 'band', rowIndex: 2, height: 4400, rule: 'exact' },
    { action: 'table', operation: 'setVerticalAlign', target: 'band', rowIndex: 1, colIndex: 1, vAlign: 'center' },
    { action: 'table', operation: 'setVerticalAlign', target: 'band', rowIndex: 2, colIndex: 1, vAlign: 'bottom' },
    { action: 'image', operation: 'insert', anchor: 'band:r1c1', sample: 'logo' },
    { action: 'style', target: 'band:r1c1', properties: { alignment: 'left', indentLeft: margin, spacingBefore: 0, spacingAfter: 0 } },
    { action: 'namedStyle', operation: 'apply', styleName: 'Title', target: 'band:r2c1:p1' },
    { action: 'namedStyle', operation: 'apply', styleName: 'Subtitle', target: 'band:r2c1:p2' },
    { action: 'style', target: 'band:r2c1:p1', properties: { color: 'FFFFFF', indentLeft: margin, indentRight: margin, spacingBefore: 0, spacingAfter: '4pt' }, placeholder: { name: 'title' } },
    { action: 'style', target: 'band:r2c1:p2', properties: { color: 'FFFFFF', indentLeft: margin, indentRight: margin, spacingBefore: 0, spacingAfter: '28pt' }, placeholder: { name: 'subtitle' } },
    // The empty paragraph of the blank document is the gap under the band.
    { action: 'style', target: blank, properties: { spacingBefore: '120pt', spacingAfter: 0, fontSize: '4pt' } },
    { action: 'insert', type: 'table', anchor: blank, position: 'after', id: 'details', width: points(textWidth), widths: ['33%', '33%', '34%'], borders: 'none', rows: [COVER_ROWS.map(([, label]) => label), COVER_ROWS.map(([value]) => value)] },
    { action: 'table', operation: 'setTableAlignment', target: 'details', align: 'center' },
    ...[1, 2, 3].flatMap((col): Operation[] => [
      { action: 'namedStyle', operation: 'apply', styleName: 'CoverLabel', target: `details:r1c${col}` },
      { action: 'namedStyle', operation: 'apply', styleName: 'CoverValue', target: `details:r2c${col}` },
      { action: 'style', target: `details:r2c${col}`, placeholder: { name: COVER_ROWS[col - 1][2] } },
    ]),
    { action: 'insert', type: 'sectionBreak', anchor: 'end', breakType: 'nextPage' },
    {
      action: 'pageSetup',
      sectionIndex: 2,
      margins: { top: points(page.top), bottom: points(page.bottom), left: points(page.left), right: points(page.right), header: points(page.header), footer: points(page.footer), gutter: points(page.gutter ?? 0) },
    },

    ...paragraph('summary', 'Executive summary', 'Heading1'),
    { action: 'bookmark', target: 'summary', name: 'astra_body_start', at: 'start' },
    ...hint('summary_text', '[Summarise the purpose, the main findings and the recommendation in a few sentences.]', 'BodyText'),
    ...paragraph('background', 'Background', 'Heading1'),
    ...hint('background_text', '[Describe the context, scope and sources the report draws on.]', 'BodyText'),
    ...paragraph('findings', 'Findings', 'Heading1'),
    ...paragraph('finding_one', 'Finding one', 'Heading2'),
    ...hint('finding_text', '[Explain the finding and the evidence for it.]', 'BodyText'),
    ...paragraph('caption', 'Table 1. Table title', 'Caption'),
    { action: 'insert', type: 'table', anchor: 'end', id: 'findings_table', tableStyle: 'AstraTable', headers: ['[Column]', '[Column]', '[Column]'], rows: [['[Value]', '[Value]', '[Value]']] },
    { action: 'table', operation: 'setCantSplit', target: 'findings_table' },
    ...[1, 2, 3].flatMap((col): Operation[] => [
      { action: 'style', target: `findings_table:r1c${col}`, placeholder: { name: `column_${col}` } },
      { action: 'style', target: `findings_table:r2c${col}`, placeholder: { name: `value_${col}` } },
    ]),
    ...paragraph('key_point', 'Key point the reader must not miss.', 'Callout'),
    ...paragraph('recommendations', 'Recommendations', 'Heading1'),
    ...hint('recommendation_1', '[First recommendation]', 'ListNumber'),
    ...hint('recommendation_2', '[Second recommendation]', 'ListNumber'),
    ...hint('recommendation_3', '[Third recommendation]', 'ListNumber'),
    ...paragraph('appendix', 'Appendix', 'Heading1'),
    ...hint('appendix_text', '[Supporting material, data tables and sources.]', 'BodyText'),
    { action: 'bookmark', target: 'appendix_text', name: 'astra_body_end', at: 'end' },

    // Word builds the contents when the document opens (or compose does, from the headings that it writes); until then the page says so.
    { action: 'field', operation: 'insertTOC', anchor: 'summary', position: 'before', title: 'Contents', levels: 3, placeholderText: 'Right-click and choose Update Field to build the contents.' },
    { action: 'insert', type: 'pageBreak', anchor: 'summary', position: 'before' },
    { action: 'pageSetup', sectionIndex: 2, pageNumberStart: 1 },
    { action: 'headerFooter', operation: 'set', targetType: 'header', sectionIndex: 2, text: '{title}' },
    { action: 'headerFooter', operation: 'set', targetType: 'footer', sectionIndex: 2, text: '\tPage {page} of {pages}' },
    // Last, so that the body section above has its own header and footer and the cover keeps the edge of the paper free in Word too.
    { action: 'pageSetup', sectionIndex: 1, bleed: true },
  ] as Operation[];
};
