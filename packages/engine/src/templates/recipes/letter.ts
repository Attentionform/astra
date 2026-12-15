import type { Operation } from '../../operation-schema';
import { letterhead } from './letterhead';
import type { Recipe } from './run';

export const letter: Recipe = (context) => {
  const paragraph = (id: string, text: string, styleName: string, properties?: Record<string, unknown>, more: Record<string, unknown> = {}): Operation[] => [
    { action: 'insert', type: 'paragraph', anchor: 'end', text, id, ...more } as Operation,
    { action: 'namedStyle', operation: 'apply', styleName, target: id } as Operation,
    ...(properties ? [{ action: 'style', target: id, properties } as Operation] : []),
  ];
  const hint = (id: string, text: string, styleName: string, properties?: Record<string, unknown>): Operation[] => paragraph(id, text, styleName, properties, { placeholder: { name: id } });
  return [
    ...letterhead(context),
    // The empty paragraph of the blank document, now below the table, draws the rule.
    { action: 'style', target: context.blank, properties: { borderBottom: { style: 'single', sz: 18, space: 6, color: context.theme.colors.accent }, spacingAfter: '16pt', fontSize: '4pt' } },
    ...hint('date', '[Date]', 'BodyText', { spacingAfter: '16pt' }),
    ...hint('recipient_name', '[Recipient name]', 'NoSpacing'),
    ...hint('recipient_address', '[Recipient address]', 'NoSpacing', { spacingAfter: '12pt' }),
    ...paragraph('subject', '[Subject line]', 'BodyText', { bold: true }),
    { action: 'style', target: 'subject', placeholder: { name: 'title' } },
    ...hint('salutation', '[Dear Name,]', 'BodyText'),
    ...hint('opening', '[Open with the reason you are writing.]', 'BodyText'),
    { action: 'bookmark', target: 'opening', name: 'astra_body_start', at: 'start' },
    ...hint('detail', '[Give the detail the reader needs, in short paragraphs.]', 'BodyText'),
    ...hint('closing', '[Close with what you ask of the reader or what happens next.]', 'BodyText'),
    { action: 'bookmark', target: 'closing', name: 'astra_body_end', at: 'end' },
    ...paragraph('sincerely', 'Sincerely,', 'BodyText', { spacingAfter: '40pt' }),
    ...hint('signature', '[Your name]', 'NoSpacing'),
  ] as Operation[];
};
