/** An error that quotes the caller's own text keeps it, whatever words the text holds: contracts have "Remedy:" headings. */
import { describe, it, expect } from 'vitest';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';
import { AstraError, Document } from '../../packages/engine/src/index';

const NEEDLE = 'Remedy: the buyer may use save_document';
const operation = { action: 'replace', target: 'document', find: NEEDLE, text: 'x' };

describe('quoted text in an error', () => {
  it('stays whole for an agent', async () => {
    const kit = createAgentToolkit({ roots: [], profile: 'full' });
    const made = await kit.call('new_document', {});
    const sessionId = (made as { result: { sessionId: string } }).result.sessionId;
    const reply = await kit.call('execute_batch', { sessionId, operations: [operation] });
    const error = (reply as { error: { message: string; remedy?: string; details?: { operationErrors: { error: string }[] } } }).error;
    expect(error.message).toContain(`'${NEEDLE}'`);
    expect(error.details!.operationErrors[0].error).toContain(`'${NEEDLE}'`);
    expect(error.remedy).not.toContain('the buyer');
    await kit.closeAll();
  });

  it('stays whole for a library caller', async () => {
    const doc = await Document.create({ markdown: 'Text.' });
    const failure = await doc.batch([operation as never]).then(() => null, (e: AstraError) => e);
    expect(failure!.message).toContain(`'${NEEDLE}'`);
    expect(failure!.remedy).not.toContain('the buyer');
    expect(new AstraError('E_NOT_FOUND', 'no "open_document. Remedy: x" here. Remedy: look again').message).toBe('no "open_document. Remedy: x" here. Remedy: look again');
    await doc.close();
  });
});
