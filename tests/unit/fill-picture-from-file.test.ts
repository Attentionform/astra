/** `fill` with a picture read from a file, through the tools that MCP, HTTP and Python use. */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { toolTable } from '../../packages/engine/src/tool-layer/tool-table';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';

const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==', 'base64');
let dir: string;
beforeAll(() => {
  dir = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'astra-fill-picture-')));
  fs.writeFileSync(path.join(dir, 'logo.png'), PNG);
});
afterAll(() => fs.rmSync(dir, { recursive: true, force: true }));

describe('execute_batch fill', () => {
  it('reads a picture value from a file in allowedDir', async () => {
    const store = createMcpSessionStore();
    const tools = toolTable();
    const { sessionId } = (await tools['new_document']!.handler(store, { template: 'letter' })) as { sessionId: string };
    const filled = (await tools['execute_batch']!.handler(store, {
      sessionId,
      allowedDir: dir,
      operations: [{ action: 'fill', values: { logo: { filePath: 'logo.png' } } }],
    })) as { ok: boolean };
    expect(filled.ok, JSON.stringify(filled)).toBe(true);
  });
});
