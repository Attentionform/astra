import { describe, it, expect, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { createBlankDocxBuffer } from '@attentionform/astra-engine';
import { createMcpSessionStore } from '../../../engine/src/tool-layer/lib/session-store';
import { GIT_HISTORY_HANDLERS, LEAN6_HANDLERS } from '../../../engine/src/tool-layer/lib/mcp-tool-adapter';

// save_document copy:true is Word's Save a Copy. The Python SDK's to_bytes() uses it; a plain save to a temporary
// outPath once moved the session onto that file, so the next save went to a deleted folder (blind evaluation ISS-11).

const dirs: string[] = [];
afterEach(async () => {
  for (const d of dirs.splice(0)) await fs.promises.rm(d, { recursive: true, force: true });
});

async function opened() {
  const store = createMcpSessionStore();
  const dir = await fs.promises.mkdtemp(path.join(os.tmpdir(), 'astra-save-copy-'));
  dirs.push(dir);
  const file = path.join(dir, 'doc.docx');
  await fs.promises.writeFile(file, createBlankDocxBuffer('blank'));
  const open = await LEAN6_HANDLERS.open_document(store, { path: file });
  if (!open.ok) throw new Error(JSON.stringify(open));
  const edit = await LEAN6_HANDLERS.execute_batch(store, {
    sessionId: open.sessionId,
    operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', text: 'Added after opening.' }],
  });
  if (!edit.ok) throw new Error(JSON.stringify(edit));
  return { store, dir, file, sessionId: open.sessionId };
}

const history = async (s: Awaited<ReturnType<typeof opened>>) => {
  const h = await GIT_HISTORY_HANDLERS.get_document_history(s.store, { sessionId: s.sessionId });
  if (!h.ok) throw new Error(JSON.stringify(h));
  return h as unknown as { totalCommits: number; documentPath: string };
};

describe('save_document copy: true', () => {
  it('writes the copy and leaves the file, the unsaved changes and the history of the session', async () => {
    const s = await opened();
    const before = await history(s);
    const original = await fs.promises.readFile(s.file);
    const copyPath = path.join(s.dir, 'copy.docx');
    const copy = await LEAN6_HANDLERS.save_document(s.store, { sessionId: s.sessionId, outPath: copyPath, copy: true });
    expect(copy.ok, JSON.stringify(copy)).toBe(true);
    if (!copy.ok) return;
    expect(copy.copy).toBe(true);
    expect(copy.commitOid).toBeUndefined();
    expect((await fs.promises.readFile(copyPath)).subarray(0, 2).toString()).toBe('PK');
    // The session's own file is untouched, and its history and path are as they were.
    expect((await fs.promises.readFile(s.file)).equals(original)).toBe(true);
    const after = await history(s);
    expect(after.totalCommits).toBe(before.totalCommits);
    expect(after.documentPath).toBe(before.documentPath);
    // No history folder was made beside the copy.
    expect(fs.existsSync(path.join(s.dir, '.astra', 'copy.docx'))).toBe(false);
    // A plain save afterwards goes to the document's own file.
    const saved = await LEAN6_HANDLERS.save_document(s.store, { sessionId: s.sessionId });
    expect(saved.ok, JSON.stringify(saved)).toBe(true);
    if (saved.ok) expect(saved.path).toBe(fs.realpathSync(s.file));
    expect((await fs.promises.readFile(s.file)).equals(original)).toBe(false);
  });

  it('needs an outPath other than the document itself', async () => {
    const s = await opened();
    const none = await LEAN6_HANDLERS.save_document(s.store, { sessionId: s.sessionId, copy: true });
    expect(none.ok).toBe(false);
    if (!none.ok) expect(none.code).toBe('E_VALIDATION');
    const same = await LEAN6_HANDLERS.save_document(s.store, { sessionId: s.sessionId, outPath: s.file, copy: true });
    expect(same.ok).toBe(false);
  });
});
