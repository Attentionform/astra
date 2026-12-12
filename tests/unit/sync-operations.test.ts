/** The operation core waits for nothing, so a new document can be built in one synchronous call (D3). */
import { describe, it, expect } from 'vitest';
import { DocxParser, OperationEngine } from '../../packages/engine/src/internal';

describe('executeBatchSync', () => {
  it('builds in one call what executeBatch builds', async () => {
    const operations = [
      { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Summary', id: 'h' },
      { action: 'namedStyle', operation: 'apply', styleName: 'Heading1', target: 'h' },
      { action: 'field', operation: 'insertTOC', anchor: 'h', position: 'before', title: 'Contents' },
      { action: 'insert', type: 'table', anchor: 'end', id: 't', rows: [['a', 'b']] },
      { action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Title' },
    ];
    const build = (): { parser: DocxParser; engine: OperationEngine } => {
      const parser = DocxParser.createNewDocument('blank');
      return { parser, engine: new OperationEngine(parser.readAST(), parser) };
    };
    const one = build();
    const result = one.engine.executeBatchSync({ operations: structuredClone(operations) } as never);
    expect(result.errors).toEqual([]);
    expect(result.appliedCount).toBe(operations.length);
    const two = build();
    expect((await two.engine.executeBatch({ operations: structuredClone(operations) } as never)).success).toBe(true);
    const words = (parser: DocxParser): string => parser.readDocumentXml().replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ');
    expect(words(one.parser)).toBe(words(two.parser));
  });

  it('gives a rejected promise, not a thrown error, from the asynchronous method', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const engine = new OperationEngine(parser.readAST(), parser);
    const call = engine.execute({ action: 'replace', target: 'nothing-there', text: 'x' } as never);
    await expect(call).rejects.toThrow();
  });

  it('execute says when there was nothing to delete', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const engine = new OperationEngine(parser.readAST(), parser);
    expect((await engine.execute({ action: 'delete', target: 'nothing-there' } as never)).warnings.join(' ')).toMatch(/nothing to delete.*nothing-there/);
  });
});
