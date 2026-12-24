import type { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';

/**
 * Calls `idle` when the server can take no more messages and owes no answer: the assistant closed the input, or a message could not be read
 * and the transport gave up, and every request already taken has been answered. Call it after `server.connect(transport)`.
 */
export function whenInputEnds(transport: StdioServerTransport, input: NodeJS.ReadableStream, idle: () => void): void {
  const open = new Set<string | number>();
  let ended = false;
  const check = (): void => {
    if (ended && open.size === 0) idle();
  };
  const end = (): void => {
    ended = true;
    check();
  };

  const deliver = transport.onmessage;
  transport.onmessage = (message) => {
    if ('method' in message) {
      if ('id' in message) open.add(message.id);
      else if (message.method === 'notifications/cancelled') {
        // A request that was called off gets no answer. The protocol library ignores the ids 0 and '', so those still run.
        const id = (message.params as { requestId?: string | number } | undefined)?.requestId;
        if (id) open.delete(id);
      }
    }
    deliver?.(message);
  };
  const send = transport.send.bind(transport);
  transport.send = async (message) => {
    await send(message);
    if (!('method' in message) && 'id' in message && message.id !== undefined) {
      open.delete(message.id);
      check();
    }
  };
  const closed = transport.onclose;
  transport.onclose = () => {
    closed?.();
    open.clear();
    end();
  };
  input.once('end', end);
}
