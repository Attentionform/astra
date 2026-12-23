/** What to do is in `remedy`, and only there; errors are of the kind a program can catch. */
import { describe, it, expect } from 'vitest';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';
import { Document, BatchError } from '../../packages/engine/src/index';

const badTable = { action: 'insert', type: 'table', anchor: 'end', headers: ['A', 'B'], rows: [['only-one']] };

describe('a batch that fails', () => {
  it('gives the operation its own remedy, not "Batch failed", and keeps it out of the message', async () => {
    const kit = createAgentToolkit({ roots: [], profile: 'full' });
    const made = await kit.call('new_document', {});
    const sessionId = (made as { result: { sessionId: string } }).result.sessionId;
    const reply = await kit.call('execute_batch', { sessionId, operations: [badTable] });
    const error = (reply as { error: { message: string; remedy?: string; details?: { operationErrors: { error: string; remedy?: string }[] } } }).error;
    expect(error.remedy).toContain('equal lengths');
    expect(error.message).not.toContain('Remedy:');
    for (const item of error.details!.operationErrors) expect(item.error).not.toContain('Remedy:');
    expect(error.details!.operationErrors[0].remedy).toContain('equal lengths');
    await kit.closeAll();
  });

  it('the TypeScript BatchError does the same', async () => {
    const doc = await Document.create();
    const failure = await doc.batch([badTable as never]).then(() => null, (e: BatchError) => e);
    expect(failure).toBeInstanceOf(BatchError);
    expect(failure!.remedy).toContain('equal lengths');
    expect(failure!.message).not.toContain('Remedy:');
    await doc.close();
  });
});
