/** What a program or an agent reads back from the toolkit: values that survive JSON, and advice it can follow. */
import { describe, expect, it } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { createAgentToolkit } from '../../packages/engine/src/agent/toolkit';
import { DocxParser } from '../../packages/engine/src/parser';
import { ENGINE_ERROR_REMEDIES } from '../../packages/engine/src/errors';

describe('the agent toolkit', () => {
  it('gives the time of a history entry as text, not as an empty object', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-reply-'));
    const file = path.join(dir, 'h.docx');
    fs.writeFileSync(file, DocxParser.createNewDocument('blank').rezip());
    const tools = createAgentToolkit({ roots: [dir], profile: 'full' });
    try {
      const { sessionId } = ((await tools.call('open_document', { path: file })) as { result: { sessionId: string } }).result;
      await tools.call('compose_document', { sessionId, markdown: 'One line.' });
      await tools.call('save_document', { sessionId });
      const reply = (await tools.call('get_document_history', { sessionId })) as { ok: boolean; result: { history: Array<{ timestamp: unknown }> } };
      expect(reply.result.history.length).toBeGreaterThan(0);
      for (const entry of reply.result.history) expect(typeof entry.timestamp).toBe('string');
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  });
});

describe('default advice', () => {
  it('names hidden text where a choice is needed, and no option that does not exist', () => {
    expect(ENGINE_ERROR_REMEDIES.E_NEEDS_CHOICE).toContain('hidden text');
    expect(ENGINE_ERROR_REMEDIES.E_AUTH).not.toContain('--key');
  });
});
