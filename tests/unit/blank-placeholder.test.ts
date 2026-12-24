/** Compose replaces the one empty paragraph of a new blank document (an explicit anchor keeps it: see templates.test.ts), and that is no changed value. */
import { describe, it, expect, afterAll } from 'vitest';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';

const dir = mkdtempSync(join(tmpdir(), 'astra-blank-'));
afterAll(() => rmSync(dir, { recursive: true, force: true }));

let n = 0;
async function compose(where: Record<string, unknown>) {
  const kit = createAgentToolkit({ roots: [dir], profile: 'full' });
  const made = await kit.call('new_document', { outPath: `${n++}.docx` });
  const sessionId = (made as { result: { sessionId: string } }).result.sessionId;
  const rows = async () => ((await kit.call('inspect_document', { sessionId })) as { result: { toonText: string } }).result.toonText.split('\n').filter((l) => /^[0-9A-F]{8} |^t_/.test(l));
  const reply = await kit.call('compose_document', { sessionId, markdown: '# Title\n\nBody.\n', ...where });
  expect(reply.ok, JSON.stringify(reply)).toBe(true);
  const after = await rows();
  const saved = (await kit.call('save_document', { sessionId })) as { result: { changedValues: { before: string; after: string }[] } };
  await kit.closeAll();
  return { after, changed: saved.result.changedValues };
}

describe('compose into a new blank document', () => {
  it('replaces the empty paragraph, and does not report its removal as a changed value', async () => {
    const { after, changed } = await compose({});
    expect(after).toHaveLength(2);
    for (const row of after) expect(row.split('|')[5].trim()).not.toBe('');
    for (const change of changed) expect(change.before === '' && change.after === '').toBe(false);
  });
});
