/** Marks in cells, ranges, patterns and table styles write the same document through every layer. */
import { describe, it, expect } from 'vitest';
import { inEveryLayer } from '../helpers/layers';

const line = { style: 'single', sz: 4, color: '000000' };
const operations = [
  { action: 'namedStyle', operation: 'create', styleName: 'Grid Paper', kind: 'table', properties: { fontSize: 13 }, tableBorders: { top: line, bottom: line, insideH: line }, headerRow: { bold: true }, bandFill: 'F2F2F2' },
  { action: 'insert', type: 'table', anchor: 'end', id: 't', headers: ['Model', 'BLEU'], rows: [['base [1]', '25.8'], ['big [2]', '26.4']], tableStyle: 'Booktabs' },
  { action: 'table', operation: 'updateCell', target: 't', rowIndex: 2, colIndex: 1, text: '**base** \\(d_k\\) [1]' },
  { action: 'table', operation: 'addRow', target: 't', cells: ['*new*<sup>†</sup>', '27.0'] },
  { action: 'style', target: 't:r1', italic: true },
  { action: 'style', target: 't', match: '\\[\\d+\\]', regex: true, matchAll: true, color: '1F4E9C' },
  { action: 'table', operation: 'setCellShading', target: 't', match: '26.4', fill: 'E6E6E6' },
  { action: 'table', operation: 'setCellAlignment', target: 't:c2', align: 'center' },
  { action: 'table', operation: 'setTableWidth', target: 't', width: 'column' },
  { action: 'insert', type: 'table', anchor: 'end', id: 'g', rows: [['a', 'b']] },
  { action: 'namedStyle', operation: 'apply', styleName: 'Grid Paper', target: 'g' },
];

describe('table ergonomics in every layer', () => {
  it('writes the same body and styles from the command line, MCP, the toolkit and Document', async () => {
    const layers = await inEveryLayer(operations);
    expect(layers.mcp).toBe(layers.document);
    expect(layers.toolkit).toBe(layers.document);
    expect(layers.cli).toBe(layers.document);
    expect(layers.document).toContain('<w:tblStyle w:val="Booktabs"/>');
    expect(layers.document).toContain('<w:tblStyle w:val="GridPaper"/>');
    expect(layers.document).toContain('<w:color w:val="1F4E9C"/>');
    expect(layers.document).toContain('w:fill="E6E6E6"');
  });
});
