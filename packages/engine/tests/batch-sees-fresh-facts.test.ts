/** Inside a batch, an operation finds the facts that the operations before it left. */
import { describe, expect, it } from 'vitest';
import { Document, OperationEngine } from '../src/index';
import { DocxParser } from '../src/parser';

describe('the model between the operations of a batch', () => {
  it('has the text and the flags of each block the last operation changed', async () => {
    const seed = await (await Document.create({ markdown: 'first words\n\n| A |\n|---|\n| b |\n' })).toBuffer();
    const parser = new DocxParser(Buffer.from(seed));
    const ast = await parser.getAST();
    const [paragraph, table] = ast.sections[0].nodes;
    const seen: Array<Record<string, unknown>> = [];
    const result = await new OperationEngine(ast, parser).executeBatch({
      operations: [
        { action: 'replace', target: paragraph.id, text: 'other words' },
        { action: 'insert', type: 'table', anchor: 'end', position: 'after', headers: ['H', 'I'], rows: [['x', 'y']] },
        { action: 'replace', target: paragraph.id, text: 'last words' },
      ] as never,
      onProgress: (_done, _total, status) => {
        if (status !== 'processing') return;
        const nodes = ast.sections.flatMap((section) => section.nodes);
        const added = nodes.filter((node) => node.type === 'table' && node.id !== table.id)[0];
        seen.push({ text: paragraph.metadata.text, dimensions: added?.metadata.tableDimensions });
      },
    });
    expect(result.errors).toEqual([]);
    expect(seen).toEqual([
      { text: 'other words', dimensions: undefined },
      { text: 'other words', dimensions: { rows: 2, cols: 2 } },
      { text: 'last words', dimensions: { rows: 2, cols: 2 } },
    ]);
  });
});
