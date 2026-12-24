/**
 * An accounts clerk reworks an invoice: corrects quantities, adds and removes lines, adds a tax column, builds a
 * heading band across the table and then lets a manager review a late change.
 */
import AdmZip from 'adm-zip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { validateDocxBuffer } from '@attentionform/astra-engine';
import { visibleShape, type Shape } from '../helpers/same-content';
import { makeDocx } from '../helpers/make-docx';
import { Workspace } from './harness';

const INVOICE = `# Invoice 2026-0417

Billed to: Harbour Logistics plc

| Item | Qty | Unit price | Amount |
|---|---|---|---|
| Analyst days | 12 | 650.00 | 7,800.00 |
| Dashboard licence | 5 | 120.00 | 600.00 |
| Travel | 1 | 310.00 | 310.00 |
| Training session | 2 | 400.00 | 800.00 |
| Total |  |  | 9,510.00 |

Payment is due within 45 days.
`;

const cell = (text: string, span = 1) =>
  `<w:tc><w:tcPr><w:tcW w:w="${2000 * span}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const BANDED =
  '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid>' + '<w:gridCol w:w="2000"/>'.repeat(4) + '</w:tblGrid>' +
  `<w:tr>${cell('Services rendered in November', 4)}</w:tr>` +
  `<w:tr>${['Item', 'Qty', 'Unit price', 'Amount'].map((t) => cell(t)).join('')}</w:tr>` +
  `<w:tr>${['Analyst days', '12', '650.00', '7,800.00'].map((t) => cell(t)).join('')}</w:tr></w:tbl>`;

type Table = Extract<Shape, { kind: 'table' }>;

const ws = new Workspace();
let table = '';

const tableOf = (name: string): Table => visibleShape(ws.read(name)).find((b): b is Table => b.kind === 'table')!;
const cellText = (blocks: Shape[]): string => blocks.map((b) => (b.kind === 'paragraph' ? b.runs.map((r) => r.text).join('') : '')).join('\n');
const grid = (name: string): string[][] => tableOf(name).rows.map((row) => row.map((cell) => cellText(cell.blocks)));
/** Grid columns each row covers; a healthy table has the same number in every row, equal to its grid. */
const coverage = (name: string): number[] => tableOf(name).rows.map((row) => row.reduce((n, c) => n + c.span, 0));
const op = (operation: string, params: Record<string, unknown>) => ({ action: 'table', operation, target: table, ...params });

beforeAll(async () => {
  ws.write('invoice.md', INVOICE);
  await ws.ok(['import', 'invoice.md', '-o', 'invoice.docx']);
  const { json } = await ws.ok(['search', 'invoice.docx', 'Dashboard licence']);
  table = String(json.matches[0].id).split(':')[0];
});

afterAll(() => ws.dispose());

describe('reworking an invoice', () => {
  it('corrects quantities, removes the travel line and adds a new one', async () => {
    await ws.batch(
      'invoice.docx',
      [
        op('updateCell', { rowIndex: 2, columnIndex: 2, text: '14' }),
        op('updateCell', { rowIndex: 2, columnIndex: 4, text: '9,100.00' }),
        op('deleteRow', { index: 4 }),
        op('addRow', { afterIndex: 4, cells: ['Data migration', '1', '1,250.00', '1,250.00'] }),
        op('updateCell', { rowIndex: 6, columnIndex: 4, text: '11,750.00' }),
      ],
      ['--out', 'lines.docx'],
    );
    expect(grid('lines.docx')).toEqual([
      ['Item', 'Qty', 'Unit price', 'Amount'],
      ['Analyst days', '14', '650.00', '9,100.00'],
      ['Dashboard licence', '5', '120.00', '600.00'],
      ['Training session', '2', '400.00', '800.00'],
      ['Data migration', '1', '1,250.00', '1,250.00'],
      ['Total', '', '', '11,750.00'],
    ]);
    expect((await validateDocxBuffer(ws.read('lines.docx'))).ok).toBe(true);
    ws.keep('invoice', 'lines.docx');
  });

  it('adds a tax column that every row gets', async () => {
    await ws.batch('lines.docx', [op('addColumn', { afterIndex: 4 }), op('updateCell', { rowIndex: 1, columnIndex: 5, text: 'Tax' })], ['--out', 'tax.docx']);
    expect(coverage('tax.docx')).toEqual([5, 5, 5, 5, 5, 5]);
    expect(grid('tax.docx')[0]).toEqual(['Item', 'Qty', 'Unit price', 'Amount', 'Tax']);
    ws.keep('invoice', 'tax.docx');
  });

  it('merging the three label cells of the total row keeps one visible cell with all their text', async () => {
    await ws.batch('tax.docx', [op('mergeCells', { fromRow: 6, fromCol: 1, toRow: 6, toCol: 3 })], ['--out', 'merged.docx']);
    const total = tableOf('merged.docx').rows[5];
    expect(total.map((c) => c.span)).toEqual([3, 1, 1]);
    expect(cellText(total[0].blocks)).toBe('Total');
  });

  it('a column added to a table that arrived from Word with a heading band stays aligned', async () => {
    ws.write('band.docx', makeDocx({ body: BANDED + '<w:p/>' }));
    const { json } = await ws.ok(['search', 'band.docx', 'Analyst days']);
    const banded = String(json.matches[0].id).split(':')[0];
    await ws.batch('band.docx', [{ action: 'table', operation: 'addColumn', target: banded, afterIndex: 2 }], ['--out', 'band-col.docx']);
    // The band grows over the new column; it does not get a stray cell at the right edge.
    expect(tableOf('band-col.docx').rows.map((row) => row.map((c) => c.span))).toEqual([[5], [1, 1, 1, 1, 1], [1, 1, 1, 1, 1]]);
  });

  it('a late line added for the manager to review is a tracked row', async () => {
    const ops = ws.write('late.json', JSON.stringify([op('addRow', { afterIndex: 5, cells: ['Rush fee', '1', '200.00', '200.00'], trackChanges: true })]));
    const result = await ws.cli(['batch', 'lines.docx', ops, '--out', 'late.docx', '--force']);
    expect(result.code, result.stderr).toBe(0);
    const xml = new AdmZip(ws.read('late.docx')).readAsText('word/document.xml');
    expect(xml).toMatch(/<w:trPr>(?:(?!<\/w:trPr>)[\s\S])*<w:ins /);
  });
});
