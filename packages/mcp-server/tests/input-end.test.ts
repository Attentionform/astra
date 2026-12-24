import { describe, it, expect, vi } from 'vitest';
import { PassThrough } from 'node:stream';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { whenInputEnds } from '../src/input-end';

const request = (id: number) => ({ jsonrpc: '2.0' as const, id, method: 'tools/call' });
const answer = (id: number) => ({ jsonrpc: '2.0' as const, id, result: {} });
const calledOff = (requestId: number) => ({ jsonrpc: '2.0' as const, method: 'notifications/cancelled', params: { requestId } });
const ended = () => new Promise((resolve) => setImmediate(resolve));

async function started() {
  const input = new PassThrough();
  const output = new PassThrough();
  output.resume();
  const transport = new StdioServerTransport(input, output);
  transport.onmessage = () => {};
  await transport.start();
  const idle = vi.fn();
  whenInputEnds(transport, input, idle);
  const receive = (message: object) => input.write(`${JSON.stringify(message)}\n`);
  return { input, transport, idle, receive };
}

describe('whenInputEnds', () => {
  it('waits for the answer of every request taken before the input ended', async () => {
    const { input, transport, idle, receive } = await started();
    receive(request(1));
    receive(request(2));
    input.end();
    await ended();
    await transport.send(answer(1));
    expect(idle).not.toHaveBeenCalled();
    await transport.send(answer(2));
    expect(idle).toHaveBeenCalledTimes(1);
  });

  it('says nothing while the input is open', async () => {
    const { transport, idle, receive } = await started();
    receive(request(1));
    await transport.send(answer(1));
    expect(idle).not.toHaveBeenCalled();
  });

  it('expects no answer to a request that was called off, except request 0, which the library still runs', async () => {
    const first = await started();
    first.receive(request(7));
    first.receive(calledOff(7));
    first.input.end();
    await ended();
    expect(first.idle).toHaveBeenCalled();

    const second = await started();
    second.receive(request(0));
    second.receive(calledOff(0));
    second.input.end();
    await ended();
    expect(second.idle).not.toHaveBeenCalled();
  });

  it('counts a transport that gave up on the input as ended', async () => {
    const { transport, idle, receive } = await started();
    receive(request(1));
    await transport.close();
    expect(idle).toHaveBeenCalled();
  });
});
