/** Line spacing, hyphenation, note marks of one's own and anchored formulas write the same document through every layer. */
import { describe, it, expect } from 'vitest';
import { inEveryLayer } from '../helpers/layers';

const operations = [
  { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Words of a paragraph', id: 'p' },
  { action: 'insert', type: 'paragraph', anchor: 'end', text: 'At least', id: 'q' },
  { action: 'style', target: 'p', lineSpacing: '12pt' },
  { action: 'style', target: 'q', lineSpacing: '14pt', lineRule: 'atLeast' },
  { action: 'pageSetup', hyphenation: true },
  { action: 'footnote', anchor: 'p', text: 'Equal contribution.', mark: '*' },
  { action: 'insert', type: 'table', anchor: 'end', id: 't', headers: ['A'], rows: [['\\(n^2\\)']], columnAlign: ['right'] },
  { action: 'insert', type: 'sectionBreak', anchor: 'end', breakType: 'continuous', columns: 2, spacing: 360 },
];

describe('typesetting in every layer', () => {
  it('writes the same body from the command line, MCP, the toolkit and Document', async () => {
    const layers = await inEveryLayer(operations);
    expect(layers.mcp).toBe(layers.document);
    expect(layers.toolkit).toBe(layers.document);
    expect(layers.cli).toBe(layers.document);
    expect(layers.document).toContain('w:lineRule="exact"');
    expect(layers.document).toContain('w:lineRule="atLeast"');
    expect(layers.document).toContain('w:customMarkFollows="1"');
    expect(layers.document).toContain('<w:t>\u200B</w:t>');
    expect(layers.document).toContain('w:space="360"');
  });
});
