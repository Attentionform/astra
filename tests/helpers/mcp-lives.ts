import { spawn } from 'node:child_process';
import * as path from 'node:path';

/**
 * Uses a running MCP server the way an assistant does: starts it, leaves it alone, calls a tool, then ends its input.
 * Rejects when the server ends before it answers. Resolves to what it wrote and the status it ended with.
 */
export async function callLate(command: string, args: string[], folder: string, env: NodeJS.ProcessEnv = process.env): Promise<{ replies: string; status: number | null }> {
  const child = spawn(command, [...args, 'mcp', '--allowed-dir', folder], { env });
  // A server that hangs is stopped, so the test fails with what happened and leaves no process behind.
  const guard = setTimeout(() => child.kill('SIGKILL'), 40_000);
  try {
    let replies = '';
    child.stdout.on('data', (chunk) => (replies += chunk));
    child.stderr.resume();
    const ended = new Promise<number | null>((resolve) => child.on('exit', resolve));
    const send = (message: object) => child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', ...message })}\n`);
    const answer = (id: number) =>
      new Promise<void>((resolve, reject) => {
        const answered = new RegExp(`"id":${id}\\b.*\\n`);
        const look = () => answered.test(replies) && resolve();
        child.stdout.on('data', look);
        void ended.then((status) => reject(new Error(`the server ended with status ${status} before it answered request ${id}`)));
        look();
      });

    send({ id: 1, method: 'initialize', params: { protocolVersion: '2025-03-26', capabilities: {}, clientInfo: { name: 'test', version: '1' } } });
    send({ method: 'notifications/initialized' });
    await answer(1);
    await new Promise((resolve) => setTimeout(resolve, 4500));
    send({ id: 2, method: 'tools/call', params: { name: 'new_document', arguments: { outPath: path.join(folder, 'late.docx'), template: 'blank' } } });
    await answer(2);
    child.stdin.end();
    return { replies, status: await ended };
  } finally {
    clearTimeout(guard);
    child.kill();
  }
}
