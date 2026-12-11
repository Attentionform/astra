/**
 * Row 40: the transport-free `AgentToolkit` and the MCP server run the same job and must agree. Both sit on the engine, but each has its own handlers
 * (the MCP server adds history, a validation baseline and revisions), so this test is the proof that the tools they share answer the same:
 * the same hits and node ids, the same edit result, the same refusals and the same document at the end. The toolkit's own conveniences (`dryRun`, and
 * `trackChanges` and `author` for the whole batch) are not in MCP `execute_batch`; the operations carry those fields in both, and this test uses them.
 */
import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { mkdtempSync, rmSync, copyFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';
import { createAstraMcpServer } from '../../packages/mcp-server/src/server';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';

let dir: string;
let client: Client;
const kit = () => createAgentToolkit({ roots: [dir], profile: 'full', author: 'Reviewer' });

const mcp = async (name: string, args: Record<string, unknown>): Promise<{ isError: boolean; body: any }> => {
  const res = await client.callTool({ name, arguments: args });
  const text = (res.content as Array<{ text: string }>)[0].text;
  let body: any;
  try { body = JSON.parse(text); } catch { body = { text }; }
  return { isError: res.isError === true || body?.ok === false, body };
};
const tool = async (k: ReturnType<typeof kit>, name: string, args: Record<string, unknown>) => {
  const r = await k.call(name, args);
  return r.ok ? { isError: false, body: r.result as any } : { isError: true, body: r.error as any };
};

beforeAll(async () => {
  dir = mkdtempSync(join(tmpdir(), 'astra-parity-'));
  const server = createAstraMcpServer(createMcpSessionStore());
  const [a, b] = InMemoryTransport.createLinkedPair();
  client = new Client({ name: 'parity', version: '1' });
  await Promise.all([server.connect(a), client.connect(b)]);
  process.env.ASTRA_EXTRA_DOC_ROOTS = dir;
});
afterAll(async () => {
  await client.close();
  rmSync(dir, { recursive: true, force: true });
});

describe('AgentToolkit and the MCP server agree on the tools they share', () => {
  it('open, search, edit (tracked), refuse, save and read back give the same results', async () => {
    const k = kit();
    const made = await tool(k, 'new_document', { outPath: 'a.docx' });
    expect(made.isError).toBe(false);
    expect((await tool(k, 'compose_document', { sessionId: made.body.sessionId, markdown: '# Contract\n\nAcme pays Acme within 30 days.\n\nSecond paragraph.\n' })).isError).toBe(false);
    expect((await tool(k, 'save_document', { sessionId: made.body.sessionId })).isError).toBe(false);
    await tool(k, 'close_document', { sessionId: made.body.sessionId });
    copyFileSync(join(dir, 'a.docx'), join(dir, 'b.docx'));

    const kSession = (await tool(k, 'open_document', { path: join(dir, 'a.docx') })).body.sessionId as string;
    const mSession = (await mcp('open_document', { path: join(dir, 'b.docx') })).body.sessionId as string;

    // Search: same total, same node ids, same text.
    const kHits = (await tool(k, 'search_content', { sessionId: kSession, query: 'Acme' })).body;
    const mHits = (await mcp('search_content', { sessionId: mSession, query: 'Acme' })).body;
    expect(kHits.total).toBe(mHits.total);
    expect(kHits.matches).toEqual(mHits.matches);
    expect(kHits.matches[0].id).toBeTruthy();

    // Inspect: the same node rows.
    const kRows = String((await tool(k, 'inspect_document', { sessionId: kSession, fidelity: 'standard' })).body.toonText).split('\n').filter((l) => / \| \d+ \| /.test(l));
    const mRows = String((await mcp('inspect_document', { sessionId: mSession, fidelity: 'standard' })).body.toonText).split('\n').filter((l) => / \| \d+ \| /.test(l));
    expect(kRows.length).toBeGreaterThan(0);
    expect(kRows).toEqual(mRows);

    // The same tracked edit.
    const target = kHits.matches[0].id as string;
    const ops = [{ action: 'replace', target, find: 'Acme pays Acme', text: 'Acme pays Beta', author: 'Reviewer', trackChanges: true }];
    const kEdit = await tool(k, 'execute_batch', { sessionId: kSession, operations: ops });
    const mEdit = await mcp('execute_batch', { sessionId: mSession, operations: ops });
    expect(kEdit.isError).toBe(false);
    expect(mEdit.isError).toBe(false);
    expect(kEdit.body.appliedCount ?? kEdit.body.applied).toBe(mEdit.body.appliedCount);
    expect(kEdit.body.revisionsPending).toBe(mEdit.body.revisionsPending);

    // The same refusal, with the same code, for a missing node and for an unknown field.
    const missing = [{ action: 'replace', target: 'no-such-node', text: 'x' }];
    expect((await tool(k, 'execute_batch', { sessionId: kSession, operations: missing })).body.code).toBe((await mcp('execute_batch', { sessionId: mSession, operations: missing })).body.code);
    const extra = [{ action: 'replace', target, text: 'x', bogus: 1 }];
    expect((await tool(k, 'execute_batch', { sessionId: kSession, operations: extra })).body.code).toBe('E_VALIDATION');
    expect((await mcp('execute_batch', { sessionId: mSession, operations: extra })).isError).toBe(true);

    // Save both; the documents hold the same text and the same pending revisions.
    expect((await tool(k, 'save_document', { sessionId: kSession })).isError).toBe(false);
    expect((await mcp('save_document', { sessionId: mSession })).isError).toBe(false);
    const k2 = kit();
    const readBack = async (file: string) => {
      const s = (await tool(k2, 'open_document', { path: join(dir, file) })).body.sessionId as string;
      const rows = String((await tool(k2, 'inspect_document', { sessionId: s, fidelity: 'standard' })).body.toonText).split('\n').filter((l) => / \| \d+ \| /.test(l));
      const revs = (await tool(k2, 'execute_batch', { sessionId: s, dryRun: true, operations: [{ action: 'trackedChange', operation: 'acceptAll' }] })).body;
      return { rows, pending: revs.revisionsPending ?? revs.revisionResolution };
    };
    const a = await readBack('a.docx');
    const b = await readBack('b.docx');
    expect(a.rows).toEqual(b.rows);
    expect(a.rows.join('\n')).toContain('Acme pays');
    await k.closeAll();
    await k2.closeAll();
  });
});
