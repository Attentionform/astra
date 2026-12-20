import { describe, it, expect, afterAll, beforeAll } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { toolTable } from '../../packages/engine/src/tool-layer/tool-table';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';

const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==', 'base64');
const dirs = [fs.mkdtempSync(path.join(os.tmpdir(), 'astra-sole-')), fs.mkdtempSync(path.join(os.tmpdir(), 'astra-other-'))];
const before = process.env['ASTRA_EXTRA_DOC_ROOTS'];
beforeAll(() => fs.writeFileSync(path.join(dirs[0]!, 'dot.png'), PNG));
afterAll(() => {
  if (before === undefined) delete process.env['ASTRA_EXTRA_DOC_ROOTS'];
  else process.env['ASTRA_EXTRA_DOC_ROOTS'] = before;
  for (const d of dirs) fs.rmSync(d, { recursive: true, force: true });
});

async function composeAndInsert() {
  const store = createMcpSessionStore();
  const tools = toolTable();
  const { sessionId } = (await tools['new_document']!.handler(store, {})) as { sessionId: string };
  const composed = (await tools['compose_document']!.handler(store, { sessionId, markdown: '![dot](dot.png)' })) as { ok: boolean };
  const inserted = (await tools['execute_batch']!.handler(store, { sessionId, operations: [{ action: 'image', operation: 'insert', anchor: 'end', filePath: 'dot.png' }] })) as { ok: boolean };
  return [composed, inserted];
}

describe('pictures for a new MCP document', () => {
  it('reads them from the folder the server was given, when it was given exactly one', async () => {
    process.env['ASTRA_EXTRA_DOC_ROOTS'] = dirs[0]!;
    for (const result of await composeAndInsert()) expect(result.ok, JSON.stringify(result)).toBe(true);
  });

  it('still asks for allowedDir when two folders were given', async () => {
    process.env['ASTRA_EXTRA_DOC_ROOTS'] = dirs.join(path.delimiter);
    for (const result of await composeAndInsert()) expect(result.ok).toBe(false);
  });
});
