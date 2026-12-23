// The line about a newer version goes with the first reply of a session, once, and leaves the result as it is.
import { afterAll, describe, expect, it } from 'vitest';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { createAstraMcpServer, setUpdateNotice } from '../../packages/mcp-server/src/server';

afterAll(() => setUpdateNotice(undefined));

describe('the update notice in the MCP server', () => {
  it('is added to the first reply only', async () => {
    const server = createAstraMcpServer();
    const client = new Client({ name: 'test', version: '1' });
    const [a, b] = InMemoryTransport.createLinkedPair();
    await Promise.all([server.connect(a), client.connect(b)]);
    setUpdateNotice('ASTra 9.9.9 is available');
    const call = async () => (await client.callTool({ name: 'open_document', arguments: { path: '/nowhere.docx' } })).content as { text: string }[];
    const first = await call();
    expect(first.map((c) => c.text).slice(1)).toEqual(['ASTra 9.9.9 is available']);
    expect(() => JSON.parse(first[0].text)).not.toThrow();
    expect(await call()).toHaveLength(1);
    await client.close();
  });
});
