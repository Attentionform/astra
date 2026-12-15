import type { Operation } from '../../operation-schema';
import { letterhead } from './letterhead';
import type { Recipe } from './run';

const FIELDS = [['To', '[Recipient]'], ['From', '[Sender]'], ['Date', '[Date]'], ['Subject', '[Subject]']] as const;

export const memo: Recipe = (context) => {
  const { theme, blank } = context;
  const paragraph = (id: string, text: string, styleName: string, more: Record<string, unknown> = {}): Operation[] => [
    { action: 'insert', type: 'paragraph', anchor: 'end', text, id, ...more } as Operation,
    { action: 'namedStyle', operation: 'apply', styleName, target: id } as Operation,
  ];
  const hint = (id: string, text: string, styleName: string): Operation[] => paragraph(id, text, styleName, { placeholder: { name: id } });
  return [
    ...letterhead(context),
    // The empty paragraph of the blank document, now below the table, draws the rule.
    { action: 'style', target: blank, properties: { borderBottom: { style: 'single', sz: 18, space: 6, color: theme.colors.accent }, spacingAfter: '16pt', fontSize: '4pt' } },
    ...paragraph('title', 'Memo', 'Title'),
    { action: 'style', target: 'title', properties: { color: theme.colors.accent } },
    { action: 'insert', type: 'table', anchor: 'end', id: 'fields', widths: ['16%', '84%'], borders: 'none', indent: -108, rows: FIELDS.map((row) => [...row]) },
    ...FIELDS.map((_field, i): Operation => ({ action: 'style', target: `fields:r${i + 1}c1`, properties: { bold: true } })),
    ...FIELDS.map(([, value], i): Operation => ({ action: 'style', target: `fields:r${i + 1}c2`, match: value, placeholder: value === '[Subject]' ? { name: 'title' } : true })),
    { action: 'insert', type: 'paragraph', anchor: 'end', text: '', id: 'rule' },
    { action: 'style', target: 'rule', properties: { borderBottom: { style: 'single', sz: 6, space: 4, color: theme.colors.rule }, spacingAfter: '8pt', fontSize: '4pt' } },
    ...paragraph('purpose', 'Purpose', 'Heading2'),
    { action: 'bookmark', target: 'purpose', name: 'astra_body_start', at: 'start' },
    ...hint('purpose_text', '[State in one or two sentences why you are writing and what you need.]', 'BodyText'),
    ...paragraph('background', 'Background', 'Heading2'),
    ...hint('background_text', '[Give the context the reader needs to act.]', 'BodyText'),
    ...paragraph('required', 'Action required', 'Heading2'),
    ...hint('first_action', '[First action, with owner and date]', 'ListBullet'),
    ...hint('second_action', '[Second action, with owner and date]', 'ListBullet'),
    { action: 'bookmark', target: 'second_action', name: 'astra_body_end', at: 'end' },
    { action: 'headerFooter', operation: 'set', targetType: 'footer', text: '\tPage {page} of {pages}' },
  ] as Operation[];
};
