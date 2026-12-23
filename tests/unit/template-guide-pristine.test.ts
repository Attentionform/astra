/** A guide applied when a document is made from a template is not an edit by the user: the first compose replaces the sample body. */
import { describe, it, expect, afterAll } from 'vitest';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';
import { TEMPLATE_NAMES } from '../../packages/engine/src/index';

const dir = mkdtempSync(join(tmpdir(), 'astra-guide-'));
afterAll(() => rmSync(dir, { recursive: true, force: true }));
type Result = { result: Record<string, unknown> };
let n = 0;

async function compose(template: string, styleGuide: string, before?: (kit: ReturnType<typeof createAgentToolkit>, sessionId: string) => Promise<unknown>): Promise<string[]> {
  const kit = createAgentToolkit({ roots: [dir], profile: 'full' });
  const made = (await kit.call('new_document', { outPath: `g${n++}.docx`, template, styleGuide })) as Result;
  const sessionId = made.result.sessionId as string;
  await before?.(kit, sessionId);
  const out = (await kit.call('compose_document', { sessionId, markdown: '# Heading here\n\nWords.\n' })) as Result;
  await kit.closeAll();
  return (out.result.warnings as string[] | undefined) ?? [];
}

describe.each(['corporate', 'legal', 'technical', 'default'])('a template with the %s guide', (guide) => {
  it.each(TEMPLATE_NAMES.filter((name) => name !== 'blank'))('%s: the sample body is replaced', async (template) => {
    expect((await compose(template, guide)).filter((w) => w.includes('TEMPLATE_REGION_EDITED'))).toEqual([]);
  });
});

describe('a template with a guide that the user then edits', () => {
  it('keeps the body', async () => {
    const warnings = await compose('technical-spec', 'corporate', async (kit, sessionId) => {
      const found = (await kit.call('search_content', { sessionId, query: 'the' })) as Result;
      const id = (found.result.matches as { id: string }[])[0].id;
      await kit.call('execute_batch', { sessionId, operations: [{ action: 'replace', target: id, text: 'My own words.' }] });
    });
    expect(warnings.join(' ')).toContain('TEMPLATE_REGION_EDITED');
  });
});
