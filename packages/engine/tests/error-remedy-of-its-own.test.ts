/**
 * An error that says how to mend it keeps that advice; the general advice about stale node ids is for a missing node only.
 */
import { describe, it, expect } from 'vitest';
import { DocxParser } from '../src/parser';
import { OperationEngine } from '../src/operation-engine';

async function fail(op: (id: string) => unknown) {
  const parser = DocxParser.createNewDocument('blank');
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  await engine.executeBatch({ operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', text: 'alpha beta', id: 'p1' }] as never });
  return engine.executeBatch({ operations: [op('p1')] as never });
}

describe('the remedy of a failed operation', () => {
  it('is that of the error when words to replace are not there', async () => {
    const result = await fail((target) => ({ action: 'replace', target, find: 'gamma', text: 'delta' }));
    expect(result.success).toBe(false);
    const said = JSON.stringify(result.errors);
    expect(said).not.toContain('Check if the target node ID is correct');
    expect(result.errors[0].hint ?? '').not.toContain('session-scoped');
  });

  it('is the stale id advice when the node is not there', async () => {
    const result = await fail(() => ({ action: 'replace', target: 'gone', text: 'delta' }));
    expect(result.errors[0].hint).toContain('Check if the target node ID is correct');
  });
});
