import { describe, it, expect } from 'vitest';
import { handleInspectDocument } from '../../../engine/src/tool-layer/lib/mcp/handlers/open-inspect';
import { createMcpSessionStore } from '../../../engine/src/tool-layer/lib/session-store';
import { toolTable } from '../../../engine/src/tool-layer/tool-table';

describe('inspect with every row, for the stdio worker', () => {
  it('answers 450 paragraphs at once, while a plain call still takes at most 200', async () => {
    const store = createMcpSessionStore();
    const tools = toolTable();
    const made = (await tools['new_document']!.handler(store, {})) as { sessionId: string };
    const sessionId = made.sessionId;
    const markdown = Array.from({ length: 450 }, (_, i) => `line ${i + 1}`).join('\n\n');
    const composed = (await tools['compose_document']!.handler(store, { sessionId, markdown })) as { ok: boolean };
    expect(composed.ok, JSON.stringify(composed)).toBe(true);
    const all = await handleInspectDocument(store, { sessionId, fidelity: 'compact' }, true);
    expect(JSON.stringify(all)).toContain('line 450');
    expect((all as { nextOffset?: number }).nextOffset ?? null).toBeNull();
    const window = await handleInspectDocument(store, { sessionId, fidelity: 'compact', limit: 200 });
    expect(JSON.stringify(window)).not.toContain('line 450');
  });
});
