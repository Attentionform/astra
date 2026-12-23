/** An error from the library names what a library caller can do: its methods, not the tools of the MCP server or flags of the command line. */
import { describe, it, expect } from 'vitest';
import { AstraError, BatchError, Document } from '../../packages/engine/src/index';

const TOOL_NAMES = /\b(inspect_document|search_content|open_document|save_document|close_document|execute_batch|compose_document|new_document|get_document_toon)\b/;

describe('the words of a library error', () => {
  it('name Document methods, in the message and the remedy', () => {
    const error = new AstraError('E_VALIDATION', 'Read it with inspect_document, then execute_batch again.', 'Use open_document, search_content or save_document.');
    expect(error.message).toBe('Read it with doc.inspect(), then doc.batch() again.');
    expect(error.remedy).toBe('Use Document.open(), doc.search() or doc.save().');
    expect(new AstraError('E_SESSION', 'gone').remedy).not.toMatch(TOOL_NAMES);
  });

  it('also from a real failing batch', async () => {
    const doc = await Document.create({ markdown: 'Text.' });
    const failure = await doc.batch([{ action: 'comment', operation: 'reply', commentId: 99, text: 'x' } as never]).then(() => null, (e: BatchError) => e);
    expect(failure).toBeInstanceOf(BatchError);
    expect(`${failure!.message} ${failure!.remedy}`).not.toMatch(TOOL_NAMES);
    await doc.close();
  });
});
