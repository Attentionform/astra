import type { Operation } from '../../operation-schema';
import type { Recipe } from './run';

/** The newsletter: a masthead with the name and an issue box, a heavy rule, then the stories in two columns. */
export const newsletter: Recipe = ({ page, theme, blank }) => {
  const textWidth = page.width - page.left - page.right - (page.gutter ?? 0);
  const textHeight = page.height - page.top - page.bottom;
  // On a small page the two columns are already full without the last two sections.
  const roomy = textWidth * textHeight >= 0.6 * 9360 * 12960;
  const paragraph = (id: string, text: string, styleName: string, more: Record<string, unknown> = {}): Operation[] => [
    { action: 'insert', type: 'paragraph', anchor: 'end', text, id, ...more } as Operation,
    { action: 'namedStyle', operation: 'apply', styleName, target: id } as Operation,
  ];
  const hint = (id: string, text: string, styleName: string): Operation[] => paragraph(id, text, styleName, { placeholder: { name: id } });
  const style = (target: string, properties: Record<string, unknown>, more: Record<string, unknown> = {}): Operation => ({ action: 'style', target, properties, ...more }) as Operation;
  return [
    { action: 'insert', type: 'table', anchor: 'start', id: 'masthead', widths: ['76%', '24%'], borders: 'none', rows: [['[Publication name]', ['[Issue]', '[Date]']]] },
    { action: 'table', operation: 'setVerticalAlign', target: 'masthead', rowIndex: 1, colIndex: 1, vAlign: 'center' },
    { action: 'table', operation: 'setVerticalAlign', target: 'masthead', rowIndex: 1, colIndex: 2, vAlign: 'center' },
    { action: 'table', operation: 'setCellShading', target: 'masthead', rowIndex: 1, colIndex: 2, fill: theme.colors.accent },
    { action: 'namedStyle', operation: 'apply', styleName: 'Title', target: 'masthead:r1c1' },
    style('masthead:r1c1', { spacingBefore: 0, spacingAfter: 0 }, { placeholder: { name: 'title' } }),
    style('masthead:r1c2:p1', { alignment: 'center', bold: true, fontSize: '14pt', color: 'FFFFFF', spacingBefore: '8pt', spacingAfter: '2pt' }, { placeholder: { name: 'issue' } }),
    style('masthead:r1c2:p2', { alignment: 'center', fontSize: '8pt', color: 'FFFFFF', spacingBefore: 0, spacingAfter: '8pt' }, { placeholder: { name: 'date' } }),
    { action: 'table', operation: 'setBorder', target: 'masthead', rowIndex: 1, border: 'bottom', sz: 36, color: theme.colors.accent },
    { action: 'table', operation: 'setCellPadding', target: 'masthead', padding: 100 },
    { action: 'insert', type: 'sectionBreak', anchor: 'end', breakType: 'continuous', id: 'masthead_end' },
    { action: 'delete', target: blank },
    style('masthead_end', { fontSize: '4pt', spacingBefore: 0, spacingAfter: '10pt' }),

    ...paragraph('lead_headline', 'Lead story headline', 'Heading1'),
    { action: 'bookmark', target: 'lead_headline', name: 'astra_body_start', at: 'start' },
    ...hint('lead_text_1', '[Open with the most important news in two or three sentences. Keep paragraphs short; columns are narrow.]', 'BodyText'),
    ...hint('lead_text_2', '[Say what changed, who it affects and what the reader should do next. Put the detail that matters most first.]', 'BodyText'),
    ...paragraph('second_headline', 'Second story headline', 'Heading2'),
    ...hint('second_text_1', '[A shorter piece. One idea, one paragraph, one next step.]', 'BodyText'),
    ...hint('second_text_2', '[Add a name, a date or a place so that the reader knows where to look.]', 'BodyText'),
    ...paragraph('pull_quote', 'A pull quote or key fact for the sidebar.', 'Callout'),
    ...paragraph('third_headline', 'Third story headline', 'Heading2'),
    ...hint('third_text_1', '[A short report from a team, a project or an event. Say what happened and what comes next.]', 'BodyText'),
    ...hint('third_text_2', '[Close with a line that invites a reply, and say where to send it.]', 'BodyText'),
    ...paragraph('brief_headline', 'In brief', 'Heading2'),
    ...[1, 2, 3, 4].flatMap((n) => hint(`brief_${n}`, '[Short item]', 'ListBullet')),
    ...(roomy
      ? [
          ...paragraph('dates_headline', 'Dates to remember', 'Heading2'),
          ...[1, 2, 3].flatMap((n) => hint(`event_${n}`, '[Date and event]', 'ListBullet')),
          ...paragraph('contact_headline', 'Contact', 'Heading2'),
          ...hint('contact_text', '[Name, email address and telephone number for questions about this issue.]', 'BodyText'),
        ]
      : []),
    { action: 'bookmark', target: roomy ? 'contact_text' : 'brief_4', name: 'astra_body_end', at: 'end' },
    { action: 'pageSetup', sectionIndex: 2, columns: 2 },
    { action: 'headerFooter', operation: 'set', targetType: 'footer', text: '\tPage {page} of {pages}' },
  ] as Operation[];
};
