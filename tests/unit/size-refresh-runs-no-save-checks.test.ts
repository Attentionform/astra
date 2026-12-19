// After a write call the session measures the size of the file. That is not a save: the checks of a save are left to
// the save, and the measured size is still the size of the file.
import { afterEach, describe, expect, it, vi } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { Document, DocxParser } from '../../packages/engine/src/index';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { handleOpenDocument } from '../../packages/engine/src/tool-layer/lib/mcp/handlers/open-inspect';
import { handleExecuteBatch } from '../../packages/engine/src/tool-layer/lib/mcp/handlers/search-batch';
import { handleSaveDocument } from '../../packages/engine/src/tool-layer/lib/mcp/handlers/save-close';

let dir: string;
afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(dir, { recursive: true, force: true });
});

describe('the size measurement after a write call', () => {
  it('runs no integrity check, records the size of the file, and leaves the checks to the save', async () => {
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-size-'));
    const file = path.join(dir, 'in.docx');
    fs.writeFileSync(file, await (await Document.create({ markdown: 'Alpha.\n\nBeta.\n' } as never)).toBuffer());
    const store = createMcpSessionStore({ allowedDirs: [dir] } as never);
    const opened = (await handleOpenDocument(store, { path: file })) as unknown as { sessionId: string };
    const check = vi.spyOn(DocxParser.prototype as never as { validateZipIntegrity: () => unknown }, 'validateZipIntegrity');
    const reply = await handleExecuteBatch(store, { sessionId: opened.sessionId, operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'Gamma.' }] });
    expect((reply as { ok?: boolean }).ok).toBe(true);
    expect(check).not.toHaveBeenCalled();
    const measured = await store.withSession(opened.sessionId, async (h) => ({ size: h.byteSize, actual: h.parser.rezip().length }));
    expect(measured.size).toBe(measured.actual);
    check.mockClear();
    expect(((await handleSaveDocument(store, { sessionId: opened.sessionId })) as { ok?: boolean }).ok).toBe(true);
    expect(check).toHaveBeenCalled();
  });
});
