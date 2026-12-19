import { describe, it, expect, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { Document } from '../../packages/engine/src/index';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { LEAN6_HANDLERS } from '../../packages/engine/src/tool-layer/lib/mcp-tool-adapter';

/** A block made in a session has the id that the saved file gives it, so the id still works after reopening. */
const tmpDirs: string[] = [];
afterEach(async () => {
  while (tmpDirs.length > 0) await fs.promises.rm(tmpDirs.pop() as string, { recursive: true, force: true }).catch(() => undefined);
});

type Block = { id: string; type: string; metadata: { text?: string } };
type Internal = { _ast: { sections: Array<{ nodes: Block[] }> } };
const blocks = (doc: unknown): Block[] => (doc as Internal)._ast.sections.flatMap((s) => s.nodes);
const ids = (list: Block[]): string[] => list.map((b) => b.id);
const open = async (markdown: string) => Document.open(await (await Document.create({ markdown })).toBuffer());
const FINAL = /^(t_)?[0-9A-F]{8}$/;

describe('ids of new blocks', () => {
  it('a batch gives new paragraphs and tables the ids of the saved file', async () => {
    const doc = await open('First.\n\nLast.\n');
    const [first] = ids(blocks(doc)) as [string];
    await doc.batch([
      { action: 'insert', anchor: first, position: 'after', type: 'paragraph', text: 'Added one.' },
      { action: 'insert', anchor: first, position: 'before', type: 'paragraph', text: 'Added two.' },
      { action: 'insert', anchor: first, position: 'after', type: 'table', rows: [['a', 'b'], ['c', 'd']] },
    ] as never);
    const live = ids(blocks(doc));
    for (const id of live) expect(id).toMatch(FINAL);
    const reopened = await Document.open(await doc.toBuffer());
    expect(ids(blocks(reopened))).toEqual(live);
  });

  it('a new block can be edited under that id, in the session and after reopening', async () => {
    const doc = await open('First.\n');
    const [first] = ids(blocks(doc)) as [string];
    await doc.batch([{ action: 'insert', anchor: first, position: 'after', type: 'paragraph', text: 'Added.' }] as never);
    const added = blocks(doc).find((b) => b.metadata.text === 'Added.')!.id;
    await doc.batch([{ action: 'replace', target: added, text: 'Edited.' }] as never);
    const reopened = await Document.open(await doc.toBuffer());
    await reopened.batch([{ action: 'replace', target: added, text: 'Edited again.' }] as never);
    expect(blocks(reopened).find((b) => b.id === added)!.metadata.text).toBe('Edited again.');
  });

  it('an id that the caller chose stays', async () => {
    const doc = await open('First.\n');
    const [first] = ids(blocks(doc)) as [string];
    await doc.batch([
      { action: 'insert', id: 'mine', anchor: first, position: 'after', type: 'paragraph', text: 'Added.' },
      { action: 'replace', target: 'mine', text: 'Edited.' },
    ] as never);
    expect(ids(blocks(doc))).toContain('mine');
  });

  it('composing and a cover page give the ids of the saved file too', async () => {
    const doc = await Document.create({ markdown: '# Heading\n\nText.\n\n| a |\n|---|\n| b |\n\n$$x=1$$\n' });
    await doc.compose('Appended.\n');
    await doc.batch([{ action: 'coverPage', template: 'report', title: 'Title' }] as never);
    const live = ids(blocks(doc));
    // A break that the cover adds has no words, and is a paragraph like any other.
    for (const id of live) expect(id).toMatch(FINAL);
    expect(ids(blocks(await Document.open(await doc.toBuffer())))).toEqual(live);
  });

  it('MCP createdNodeIds still name the blocks after save and reopen', async () => {
    const dir = await fs.promises.mkdtemp(path.join(os.tmpdir(), 'astra-newids-'));
    tmpDirs.push(dir);
    const file = path.join(dir, 'doc.docx');
    await fs.promises.writeFile(file, await (await Document.create({ markdown: 'First.\n' })).toBuffer());
    const store = createMcpSessionStore();
    const opened = await LEAN6_HANDLERS.open_document(store, { path: file });
    if (!opened.ok) throw new Error('open failed');
    const sessionId = opened.sessionId;
    const first = store.get(sessionId)!.ast.sections[0]!.nodes[0]!.id;
    const batch = await LEAN6_HANDLERS.execute_batch(store, {
      sessionId,
      operations: [
        { action: 'insert', anchor: first, position: 'after', type: 'paragraph', text: 'Added.' },
        { action: 'insert', anchor: first, position: 'after', type: 'table', rows: [['a']] },
      ],
    });
    if (!batch.ok) throw new Error(JSON.stringify(batch));
    expect(batch.createdNodeIds).toHaveLength(2);
    for (const id of batch.createdNodeIds) expect(id).toMatch(FINAL);
    expect(batch.results.flatMap((r) => r.createdNodeIds).sort()).toEqual([...batch.createdNodeIds].sort());
    await LEAN6_HANDLERS.save_document(store, { sessionId });
    const saved = ids(blocks(await Document.open(await fs.promises.readFile(file))));
    for (const id of batch.createdNodeIds) expect(saved).toContain(id);
  });
});
