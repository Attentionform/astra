import type { Operation } from '../../operation-schema';
import type { Recipe } from './run';

const META = [
  ['Invoice number', '[Invoice number]', 'invoice_number'],
  ['Issue date', '[Date]', 'issue_date'],
  ['Due date', '[Date]', 'due_date'],
] as const;
const ROWS = [1, 2, 3] as const;
const COLUMNS = [
  ['[Item or service]', 'item'],
  ['[Qty]', 'qty'],
  ['[Price]', 'price'],
  ['[Amount]', 'amount'],
] as const;
const PARTIES = [
  ['From', 'business', ['[Your business name]', '[Address]', '[Email]']],
  ['Bill to', 'client', ['[Client name]', '[Address]', '[Email]']],
] as const;
const PARTY_PARTS = ['name', 'address', 'email'] as const;

export const invoice: Recipe = ({ theme, blank }) => {
  const paragraph = (id: string, text: string, styleName: string, more: Record<string, unknown> = {}): Operation[] => [
    { action: 'insert', type: 'paragraph', anchor: 'end', text, id, ...more } as Operation,
    { action: 'namedStyle', operation: 'apply', styleName, target: id } as Operation,
  ];
  const spacer = (id: string, after: string): Operation[] => [
    { action: 'insert', type: 'paragraph', anchor: 'end', text: '', id } as Operation,
    { action: 'style', target: id, properties: { fontSize: '4pt', spacingBefore: 0, spacingAfter: after } } as Operation,
  ];
  const named = (target: string, match: string, name: string): Operation => ({ action: 'style', target, match, placeholder: { name } }) as Operation;
  return [
    // Logo at the left, the word at the right, and a heavy rule below. The empty paragraph of the blank document draws the rule.
    { action: 'insert', type: 'table', anchor: 'start', id: 'top', widths: ['50%', '50%'], borders: 'none', indent: -108, rows: [['', 'INVOICE']] },
    { action: 'table', operation: 'setVerticalAlign', target: 'top', rowIndex: 1, colIndex: 1, vAlign: 'center' },
    { action: 'table', operation: 'setVerticalAlign', target: 'top', rowIndex: 1, colIndex: 2, vAlign: 'center' },
    { action: 'image', operation: 'insert', anchor: 'top:r1c1', sample: 'logo' },
    { action: 'style', target: 'top:r1c1', properties: { alignment: 'left', spacingBefore: 0, spacingAfter: 0 } },
    { action: 'namedStyle', operation: 'apply', styleName: 'Title', target: 'top:r1c2' },
    { action: 'style', target: 'top:r1c2', properties: { alignment: 'right', fontSize: '28pt', bold: true, color: theme.colors.accent, letterSpacing: '3pt', spacingBefore: 0, spacingAfter: 0 } },
    { action: 'style', target: blank, properties: { borderBottom: { style: 'single', sz: 36, space: 6, color: theme.colors.accent }, spacingAfter: '14pt', fontSize: '4pt' } },

    { action: 'insert', type: 'table', anchor: 'end', id: 'meta', width: '50%', widths: ['50%', '50%'], borders: 'none', indent: -108, rows: META.map(([label, value]) => [label, value]) },
    ...META.map((_row, i): Operation => ({ action: 'style', target: `meta:r${i + 1}c1`, properties: { bold: true, fontSize: '10pt' } })),
    ...META.map(([, value, name], i): Operation => ({ action: 'style', target: `meta:r${i + 1}c2`, properties: { alignment: 'right', fontSize: '10pt' }, match: value, placeholder: { name } })),
    ...spacer('gap_1', '18pt'),

    { action: 'insert', type: 'table', anchor: 'end', id: 'parties', widths: ['50%', '50%'], borders: 'none', indent: -108, rows: [PARTIES.map(([label]) => label.toUpperCase()), PARTIES.map(([, , lines]) => [...lines])] },
    ...PARTIES.map((_party, i): Operation => ({ action: 'style', target: `parties:r1c${i + 1}`, properties: { bold: true, fontSize: '8pt', letterSpacing: '1.5pt', color: theme.colors.muted, spacingAfter: '2pt' } })),
    ...PARTIES.flatMap(([, who, lines], i) =>
      lines.flatMap((line, j): Operation[] => [
        { action: 'style', target: `parties:r2c${i + 1}:p${j + 1}`, properties: j === 0 ? { fontSize: '12pt', spacingAfter: '2pt' } : { fontSize: '10pt', color: theme.colors.muted, spacingAfter: '2pt' } } as Operation,
        named(`parties:r2c${i + 1}:p${j + 1}`, line, `${who}_${PARTY_PARTS[j]}`),
      ]),
    ),
    ...spacer('gap_2', '18pt'),

    {
      action: 'insert', type: 'table', anchor: 'end', id: 'items', tableStyle: 'AstraTableMinimal', widths: ['49%', '11%', '19%', '21%'],
      columnAlign: ['left', 'right', 'right', 'right'],
      headers: ['Description', 'Qty', 'Unit price', 'Amount'],
      rows: ROWS.map(() => COLUMNS.map(([text]) => text)),
    },
    { action: 'table', operation: 'setBorder', target: 'items', rowIndex: 1, border: 'bottom', sz: 12, color: theme.colors.accent },
    ...ROWS.map((row): Operation => ({ action: 'table', operation: 'setBorder', target: 'items', rowIndex: row + 1, border: 'bottom', sz: 4, color: theme.colors.rule }) as Operation),
    { action: 'table', operation: 'setCantSplit', target: 'items' },
    ...ROWS.flatMap((row) => COLUMNS.map(([text, name], c): Operation => ({ action: 'style', target: `items:r${row + 1}c${c + 1}`, properties: { fontSize: '10pt', color: theme.colors.muted }, match: text, placeholder: { name: `${name}_${row}` } }) as Operation)),
    ...spacer('gap_3', '8pt'),

    { action: 'insert', type: 'table', anchor: 'end', id: 'totals', width: '42%', widths: ['50%', '50%'], borders: 'none', rows: [['Subtotal', '[Amount]'], ['Tax', '[Amount]'], ['Total due', '[Amount]']] },
    { action: 'table', operation: 'setTableAlignment', target: 'totals', align: 'right' },
    ...['subtotal', 'tax', 'total'].flatMap((name, i): Operation[] => [
      { action: 'style', target: `totals:r${i + 1}c1`, properties: { fontSize: i === 2 ? '13pt' : '10pt', bold: i === 2 } } as Operation,
      { action: 'style', target: `totals:r${i + 1}c2`, properties: { alignment: 'right', fontSize: i === 2 ? '13pt' : '10pt', bold: i === 2 }, match: '[Amount]', placeholder: { name } } as Operation,
    ]),
    ...[1, 2].flatMap((col): Operation[] => [
      { action: 'table', operation: 'setCellShading', target: 'totals', rowIndex: 3, colIndex: col, fill: theme.colors.accent },
      { action: 'table', operation: 'setCellTextColor', target: 'totals', rowIndex: 3, colIndex: col, color: 'FFFFFF' },
    ]),
    { action: 'table', operation: 'setCellPadding', target: 'totals', padding: 100 },
    { action: 'table', operation: 'setKeepTogether', target: 'totals' },

    ...paragraph('payment', 'Payment details', 'Heading2'),
    { action: 'bookmark', target: 'payment', name: 'astra_body_start', at: 'start' },
    ...paragraph('payment_text', '[Bank, account name, account number or payment link]', 'BodyText', { placeholder: { name: 'payment' } }),
    ...paragraph('notes', 'Notes', 'Heading2'),
    ...paragraph('notes_text', '[Payment terms, late fees or a thank-you note.]', 'BodyText', { placeholder: { name: 'notes' } }),
    { action: 'bookmark', target: 'notes_text', name: 'astra_body_end', at: 'end' },
    { action: 'headerFooter', operation: 'set', targetType: 'footer', text: '\tPage {page} of {pages}' },
  ] as Operation[];
};
