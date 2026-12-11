/** `describe_operation` and the short form of `execute_batch` in `tools/list` (row 62), through a real MCP client and server. */
import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { createAstraMcpServer } from '../../packages/mcp-server/src/server';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { operationActions } from '../../packages/engine/src/internal';

describe('describe_operation over MCP', () => {
  let client: Client;
  beforeAll(async () => {
    const server = createAstraMcpServer(createMcpSessionStore());
    const [a, b] = InMemoryTransport.createLinkedPair();
    client = new Client({ name: 'test', version: '1' });
    await Promise.all([server.connect(a), client.connect(b)]);
  });
  afterAll(async () => client.close());

  const call = async (name: string, args: Record<string, unknown>) => {
    const res = await client.callTool({ name, arguments: args });
    const text = (res.content as Array<{ text: string }>)[0].text;
    return { isError: res.isError === true, text, json: JSON.parse(text) as Record<string, unknown> };
  };

  it('tools/list carries execute_batch in its short form and under 60,000 characters in all', async () => {
    const { tools } = await client.listTools();
    expect(tools.map((t) => t.name)).toContain('describe_operation');
    expect(JSON.stringify(tools).length).toBeLessThan(60_000);
    const batch = tools.find((t) => t.name === 'execute_batch')!;
    expect(JSON.stringify(batch.inputSchema).length).toBeLessThan(4_000);
  });

  it('describes every action with its schema and examples, in one line of JSON', async () => {
    for (const action of operationActions()) {
      const r = await call('describe_operation', { action });
      expect(r.isError, action).toBe(false);
      expect(r.text.includes('\n'), `${action}: reply is compact`).toBe(false);
      expect(r.json).toMatchObject({ ok: true, action });
      expect((r.json.schema as { properties: { action: { const: string } } }).properties.action.const).toBe(action);
      expect(Object.keys(r.json.examples as object).length, action).toBeGreaterThan(0);
    }
    const table = (await call('describe_operation', { action: 'table' })).json;
    expect(table.operations).toContain('updateCell');
    expect((await call('describe_operation', { action: 'insert' })).json.types).toContain('paragraph');
  });

  it('refuses an action that does not exist, and execute_batch still refuses what the short form would let through', async () => {
    const bad = await call('describe_operation', { action: 'nope' }).catch((e: Error) => ({ isError: true, text: e.message, json: {} }));
    expect(bad.isError).toBe(true);
    const strict = await client.callTool({ name: 'execute_batch', arguments: { sessionId: 's', operations: [{ action: 'replace', target: 'a', text: 'b', bogus: 1 }] } });
    expect(strict.isError).toBe(true);
  });
});
