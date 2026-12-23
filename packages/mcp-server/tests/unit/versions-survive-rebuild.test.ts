import { describe, it, expect, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { Document, OperationEngine } from '../../../engine/src/index';
import { createMcpSessionStore } from '../../../engine/src/tool-layer/lib/session-store';
import { LEAN6_HANDLERS, GIT_HISTORY_HANDLERS } from '../../../engine/src/tool-layer/lib/mcp-tool-adapter';
import { handleComposeDocument } from '../../../engine/src/tool-layer/tools/compose-document';

const tmpDirs: string[] = [];
afterEach(async () => {
  while (tmpDirs.length > 0) await fs.promises.rm(tmpDirs.pop() as string, { recursive: true, force: true }).catch(() => undefined);
});

type Block = { id: string; version: number; metadata: { text?: string } };
const blocks = (ast: { sections: Array<{ nodes: unknown[] }> }) => ast.sections.flatMap((s) => s.nodes) as Block[];
const versionOf = (ast: Parameters<typeof blocks>[0], id: string) => blocks(ast).find((b) => b.id === id)!.version;

describe('block versions after the document is rebuilt', () => {
  it('compose, scrub and normalize keep the version of a block they leave alone', async () => {
        // Opened from bytes: the ids are the paragraph ids of the file, which every rebuild keeps.
    const doc = await Document.open(await (await Document.create({ markdown: 'First.\n\nSecond.\n' })).toBuffer());
    const [id, other] = blocks((doc as unknown as { _ast: Parameters<typeof blocks>[0] })._ast).map((b) => b.id) as [string, string];
    await doc.batch([{ action: 'replace', target: id, find: 'First.', text: 'First, edited.', expectedVersion: 1 }] as never);
    for (const rebuild of [() => doc.compose('Appended.\n'), () => doc.sanitize(), () => doc.normalize()]) {
      await rebuild();
      // The number handed out before the edit must never pass again.
      await expect(doc.batch([{ action: 'replace', target: id, find: 'edited', text: 'lost', expectedVersion: 1 }] as never)).rejects.toThrow(/version/i);
      await doc.batch([{ action: 'replace', target: other, find: 'Second', text: 'Other', expectedVersion: 1 }] as never, { dryRun: true });
    }
  });

  it('a revert moves a block that changes back to a number nobody has seen', async () => {
    const dir = await fs.promises.mkdtemp(path.join(os.tmpdir(), 'astra-versions-'));
    tmpDirs.push(dir);
    const file = path.join(dir, 'doc.docx');
    await fs.promises.writeFile(file, await (await Document.create({ markdown: 'First.\n\nSecond.\n' })).toBuffer());
    const store = createMcpSessionStore();
    const opened = await LEAN6_HANDLERS.open_document(store, { path: file });
    if (!opened.ok) throw new Error('open failed');
    const sessionId = opened.sessionId;
    const ast = () => store.get(sessionId)!.ast;
    const history = await GIT_HISTORY_HANDLERS.get_document_history(store, { sessionId });
    if (!history.ok) throw new Error('history failed');
    const id = blocks(ast())[0]!.id;
    const other = blocks(ast())[1]!.id;
    expect((await LEAN6_HANDLERS.execute_batch(store, { sessionId, operations: [{ action: 'replace', target: id, find: 'First.', text: 'First, edited.' }] })).ok).toBe(true);
    expect((await LEAN6_HANDLERS.save_document(store, { sessionId, message: 'edit' })).ok).toBe(true);
    const reverted = await GIT_HISTORY_HANDLERS.revert_document(store, { sessionId, commitId: history.history.at(-1)!.commitId, message: 'back' });
    expect(reverted, JSON.stringify(reverted)).toMatchObject({ ok: true });
    expect(blocks(ast())[0]!.metadata.text).toBe('First.');
    expect(versionOf(ast(), id)).toBe(3);
    expect(versionOf(ast(), other)).toBe(1);
  });

  it('compose_document keeps versions', async () => {
    const dir = await fs.promises.mkdtemp(path.join(os.tmpdir(), 'astra-versions-'));
    tmpDirs.push(dir);
    const file = path.join(dir, 'doc.docx');
    await fs.promises.writeFile(file, await (await Document.create({ markdown: 'First.\n' })).toBuffer());
    const store = createMcpSessionStore();
    const opened = await LEAN6_HANDLERS.open_document(store, { path: file });
    if (!opened.ok) throw new Error('open failed');
    const sessionId = opened.sessionId;
    const ast = () => store.get(sessionId)!.ast;
    const id = blocks(ast())[0]!.id;
    await LEAN6_HANDLERS.execute_batch(store, { sessionId, operations: [{ action: 'replace', target: id, find: 'First.', text: 'First, edited.' }] });
    await handleComposeDocument(store, { sessionId, markdown: 'Appended.\n' });
    expect(blocks(ast())).toHaveLength(2);
    expect(versionOf(ast(), id)).toBe(2);
  });
});

describe('expectedVersion', () => {
  it('guards the block that every kind of operation names', async () => {
    const doc = await Document.create({ markdown: 'Word one.\n\n- item\n\n| a | b |\n|---|---|\n| cell | d |\n' });
    const ast = () => (doc as unknown as { _ast: Parameters<typeof blocks>[0] })._ast;
    const [text, item] = blocks(ast()).map((b) => b.id) as [string, string];
    const table = blocks(ast()).find((b) => b.id !== text && (b as { type?: string }).type === 'table')!.id;
    const stale = [
      { action: 'replace', target: text, find: 'one', text: 'two' },
      { action: 'replace', target: `${table}:r2c1`, find: 'cell', text: 'x' },
      { action: 'style', target: text, properties: { bold: true } },
      { action: 'list', operation: 'changeLevel', target: item, level: 1 },
      { action: 'bookmark', operation: 'insert', target: text, name: 'mark' },
      { action: 'comment', operation: 'insert', target: text, text: 'why', author: 'A' },
      { action: 'footnote', operation: 'insert', anchor: text, text: 'note' },
      { action: 'delete', target: text },
    ];
    for (const operation of stale) {
      await expect(doc.batch([{ ...operation, expectedVersion: 7 }] as never, { dryRun: true }), JSON.stringify(operation)).rejects.toThrow(/Version mismatch/);
      await expect(doc.batch([{ ...operation, expectedVersion: 1 }] as never, { dryRun: true }), JSON.stringify(operation)).resolves.toMatchObject({ success: true });
    }
    await expect(doc.batch([{ action: 'replace', target: 'document', find: 'one', text: 'two', expectedVersion: 1 }] as never)).rejects.toThrow(/names none/);
  });

  it('guards a single operation run with execute too', async () => {
    const doc = await Document.create({ markdown: 'Word one.\n' });
    const inner = doc as unknown as { _ast: Parameters<typeof blocks>[0]; _parser: ConstructorParameters<typeof OperationEngine>[1] };
    const engine = new OperationEngine(inner._ast as never, inner._parser);
    const target = blocks(inner._ast)[0]!.id;
    await expect(engine.execute({ action: 'bookmark', target, name: 'stale', expectedVersion: 9 } as never)).rejects.toThrow(/Version mismatch/);
  });

  it('refuses a version for a header or note paragraph, which carries none', async () => {
    const doc = await Document.create({ markdown: 'Body.\n' });
    const id = blocks((doc as unknown as { _ast: Parameters<typeof blocks>[0] })._ast)[0]!.id;
    await doc.batch([{ action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Draft head' }, { action: 'footnote', anchor: id, text: 'Draft note' }] as never);
    const parser = (doc as unknown as { _parser: { getHeaderFooterParagraphIds(): Array<{ ids: string[] }>; getNoteParagraphIds(): Array<{ ids: string[] }> } })._parser;
    const found = [...parser.getHeaderFooterParagraphIds(), ...parser.getNoteParagraphIds()].flatMap((part) => part.ids);
    expect(found.length).toBeGreaterThanOrEqual(2);
    for (const target of found) {
      await expect(doc.batch([{ action: 'replace', target, find: 'Draft', text: 'First', expectedVersion: 1 }] as never)).rejects.toThrow(/carries no version/);
    }
  });
});
