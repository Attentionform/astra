/** The node ids that history names for a version are ids the document has, not the working names compose gives its blocks. */
import { describe, it, expect, afterAll } from 'vitest';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';

const dir = mkdtempSync(join(tmpdir(), 'astra-ids-'));
afterAll(() => rmSync(dir, { recursive: true, force: true }));

describe('affectedNodeIds after compose', () => {
  it('names only nodes of the document', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'full' });
    const made = await kit.call('new_document', { outPath: 'a.docx' });
    const sessionId = (made as { result: { sessionId: string } }).result.sessionId;
    await kit.call('compose_document', { sessionId, markdown: '# T\n\nBody with a note[^1] and **bold**.\n\n| a |\n|---|\n| 1 |\n\n[^1]: Note.\n' });
    await kit.call('save_document', { sessionId });
    const history = (await kit.call('get_document_history', { sessionId })) as { result: { history: { affectedNodeIds: string[] }[] } };
    const seen = ((await kit.call('inspect_document', { sessionId })) as { result: { toonText: string } }).result.toonText;
    const affected = history.result.history[0].affectedNodeIds;
    expect(affected.length).toBeGreaterThan(0);
    for (const id of affected) {
      expect(id).not.toMatch(/^md/);
      expect(seen).toContain(id);
    }
    await kit.closeAll();
  });
});
