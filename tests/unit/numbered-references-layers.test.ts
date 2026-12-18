/** Numbered equations, captions and cross-references write the same document through every layer. */
import { describe, it, expect } from 'vitest';
import { inEveryLayer } from '../helpers/layers';

const operations = [
  { action: 'insert', type: 'paragraph', anchor: 'end', id: 'h', text: 'Model' },
  { action: 'namedStyle', operation: 'apply', styleName: 'Heading 1', target: 'h' },
  { action: 'list', operation: 'create', listType: 'outline', target: ['h'] },
  { action: 'field', operation: 'setNumbering', equationFormat: '({chapter}.{n})', restart: 'heading1' },
  { action: 'equation', operation: 'insert', anchor: 'end', latex: 'a=b', label: 'first', id: 'e' },
  { action: 'insert', type: 'table', anchor: 'end', id: 't', headers: ['A'], rows: [['1']] },
  { action: 'table', operation: 'setCaption', target: 't', captionText: 'Results', label: 'res' },
  { action: 'insert', type: 'paragraph', anchor: 'end', id: 'p', text: 'See ' },
  { action: 'footnote', anchor: 'p', text: 'A note', label: 'note' },
  { action: 'field', operation: 'setLabel', anchor: 'h', kind: 'sec', label: 'model' },
  { action: 'field', operation: 'insertRef', anchor: 'p', kind: 'eq', label: 'first', format: 'full' },
  { action: 'field', operation: 'insertRef', anchor: 'p', kind: 'tab', label: 'res' },
  { action: 'field', operation: 'insertRef', anchor: 'p', kind: 'sec', label: 'model' },
  { action: 'field', operation: 'insertRef', anchor: 'p', kind: 'fn', label: 'note' },
  { action: 'field', operation: 'insertRef', anchor: 'p', kind: 'page', label: 'first' },
];

describe('numbering and cross-references in every layer', () => {
  it('writes the same body from the command line, MCP, the toolkit and Document', async () => {
    const layers = await inEveryLayer(operations);
    expect(layers.mcp).toBe(layers.document);
    expect(layers.toolkit).toBe(layers.document);
    expect(layers.cli).toBe(layers.document);
    expect(layers.document).toContain('REF _Ref_sec_model \\r \\h');
    expect(layers.document).toContain('STYLEREF 1 \\n');
    expect(layers.document).toContain('NOTEREF _Ref_fn_note');
  });
});
