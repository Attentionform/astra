/** An assistant cannot turn on loading from the network by itself. */
import { describe, expect, it } from 'vitest';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { createAstraMcpServer } from '../../packages/mcp-server/src/server';

describe('allowNetworkReferences over MCP', () => {
  it('is refused unless the person who runs the server allowed it', async () => {
    const before = process.env.ASTRA_ALLOW_NETWORK_REFERENCES;
    delete process.env.ASTRA_ALLOW_NETWORK_REFERENCES;
    const server = createAstraMcpServer();
    const [near, far] = InMemoryTransport.createLinkedPair();
    const client = new Client({ name: 'test', version: '1' });
    await Promise.all([server.connect(far), client.connect(near)]);
    try {
      for (const name of ['export_document', 'visual_inspect']) {
        const args = name === 'export_document' ? { sessionId: 'sess_x', format: 'pdf', allowNetworkReferences: true } : { sessionId: 'sess_x', withVisual: true, allowNetworkReferences: true };
        const result = (await client.callTool({ name, arguments: args })) as { content: Array<{ text: string }> };
        expect(result.content[0]!.text, name).toContain('ASTRA_ALLOW_NETWORK_REFERENCES');
      }
    } finally {
      await client.close();
      if (before !== undefined) process.env.ASTRA_ALLOW_NETWORK_REFERENCES = before;
    }
  });
});
