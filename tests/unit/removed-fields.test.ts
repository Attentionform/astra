/** A field that an earlier version took is refused with the name that replaces it, by the schema itself, so that every way in says it. */
import { describe, it, expect } from 'vitest';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { createAstraMcpServer } from '../../packages/mcp-server/src/server';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';

async function client(): Promise<Client> {
  const [a, b] = InMemoryTransport.createLinkedPair();
  const server = createAstraMcpServer(createMcpSessionStore());
  const c = new Client({ name: 't', version: '1' });
  await Promise.all([server.connect(a), c.connect(b)]);
  return c;
}

const said = async (c: Client, name: string, args: Record<string, unknown>): Promise<string> =>
  JSON.stringify(await c.callTool({ name, arguments: args }).catch((e: Error) => e.message));

describe('a removed page field, over MCP', () => {
  it('names its replacement, in a new document and in pageSetup', async () => {
    const c = await client();
    expect(await said(c, 'new_document', { pageSize: 'A4' })).toContain('page.size');
    expect(await said(c, 'new_document', { marginTop: 1440 })).toContain('page.margins.top');
    const setup = await said(c, 'execute_batch', { sessionId: 'x', operations: [{ action: 'pageSetup', marginTop: 1440, pageSize: 'A4' }] });
    expect(setup).toContain('margins.top');
    expect(setup).toContain('paperSize');
    await c.close();
  });
});
