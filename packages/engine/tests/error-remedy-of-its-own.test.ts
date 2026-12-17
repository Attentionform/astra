/**
 * An error that says how to mend it keeps that advice; the general advice about stale node ids is for a missing node only.
 */
import { describe, it, expect } from 'vitest';
import { DocxParser } from '../src/parser';
import { OperationEngine } from '../src/operation-engine';
import { createMcpSessionStore } from '../src/tool-layer/lib/session-store';
import { handleExecuteBatch } from '../src/tool-layer/lib/mcp/handlers/search-batch';
import { handleNewDocument } from '../src/tool-layer/tools/new-document';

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

describe('the remedy that the MCP tool answers with', () => {
  it('is that of the error, for the call and for each operation', async () => {
    const store = createMcpSessionStore();
    const opened = (await handleNewDocument(store, {})) as { sessionId: string };
    const failed = (await handleExecuteBatch(store, { sessionId: opened.sessionId, operations: [{ action: 'replace', target: 'document', find: 'gamma', text: 'delta' }] })) as unknown as {
      remedy?: string;
      operationErrors?: { remedy?: string }[];
    };
    expect(failed.remedy).toContain('Check the exact text');
    expect(failed.operationErrors?.[0].remedy).toContain('Check the exact text');
  });
});
