/** The letterhead of memo and letter: a logo place, the company's name and address at the right, and a rule below. */
import type { Operation } from '../../operation-schema';
import type { RecipeContext } from './run';

const ADDRESS = ['[Street, city, postal code]', '[Email]', '[Phone]'] as const;

export function letterhead({ theme }: RecipeContext): Operation[] {
  return [
    { action: 'insert', type: 'table', anchor: 'start', id: 'letterhead', widths: ['43%', '57%'], borders: 'none', indent: -108, rows: [['', ['[Company name]', ADDRESS.join('  ·  ')]]] },
    { action: 'table', operation: 'setVerticalAlign', target: 'letterhead', rowIndex: 1, colIndex: 1, vAlign: 'center' },
    { action: 'table', operation: 'setVerticalAlign', target: 'letterhead', rowIndex: 1, colIndex: 2, vAlign: 'center' },
    { action: 'image', operation: 'insert', anchor: 'letterhead:r1c1', sample: 'logo' },
    { action: 'style', target: 'letterhead:r1c1', properties: { alignment: 'left', spacingBefore: 0, spacingAfter: 0 } },
    { action: 'style', target: 'letterhead:r1c2:p1', properties: { alignment: 'right', fontSize: '14pt', bold: true, color: theme.colors.accent, spacingAfter: '2pt' } },
    { action: 'style', target: 'letterhead:r1c2:p1', placeholder: true },
    { action: 'style', target: 'letterhead:r1c2:p2', properties: { alignment: 'right', fontSize: '9pt', color: theme.colors.muted, spacingAfter: 0 } },
    ...ADDRESS.map((part): Operation => ({ action: 'style', target: 'letterhead:r1c2:p2', match: part, placeholder: true })),
  ] as Operation[];
}
