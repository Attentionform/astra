/** `checksum` is worked out when it is read, and it is always that of the block as it now is. */
import { createHash } from 'node:crypto';
import { XMLSerializer } from '@xmldom/xmldom';
import { describe, expect, it } from 'vitest';
import { Document } from '../src/index';

type Doc = Awaited<ReturnType<typeof Document.create>>;
const nodes = (doc: Doc) => doc.ast.sections.flatMap((section) => section.nodes);
const hash = (node: ReturnType<typeof nodes>[number]) => createHash('sha256').update(new XMLSerializer().serializeToString(node.xml as never), 'utf8').digest('hex');
const notLazy = (doc: Doc) => nodes(doc).filter((node) => Object.getOwnPropertyDescriptor(node, 'checksum')?.get === undefined).map((node) => node.id);
const stale = (doc: Doc) => nodes(doc).filter((node) => node.checksum !== hash(node)).map((node) => `${node.type}:${node.id}`);
const start = async () => Document.open(await (await Document.create({ markdown: 'one\n\n| A | B |\n|---|---|\n| c | d |\n\nend\n' })).toBuffer());

describe('checksum', () => {
  it('is not worked out on open, nor by the copy an edit takes', async () => {
    const doc = await start();
    expect(notLazy(doc)).toEqual([]);
    await doc.batch([{ action: 'replace', target: nodes(doc)[0]!.id, text: 'uno' }] as never);
    expect(notLazy(doc)).toEqual([]);
    expect(stale(doc)).toEqual([]);
  });

  it('is that of the block after each kind of edit, also when it was read before', async () => {
    const doc = await start();
    const [first, table] = nodes(doc).map((node) => node.id);
    expect(stale(doc)).toEqual([]);
    const edits = [
      { action: 'replace', target: first, text: 'uno' },
      { action: 'style', target: first, bold: true },
      { action: 'table', operation: 'updateCell', target: table, row: 2, col: 2, text: 'new' },
      { action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'added' },
      { action: 'chart', operation: 'insert', anchor: 'end', chartType: 'column', title: 'T', categories: ['x'], series: [{ name: 's', values: [1] }] },
    ];
    for (const edit of edits) {
      await doc.batch([edit] as never);
      expect(stale(doc), JSON.stringify(edit)).toEqual([]);
      expect(notLazy(doc), JSON.stringify(edit)).toEqual([]);
    }
  });

  it('is kept by a failed batch and a dry run', async () => {
    const doc = await start();
    const before = nodes(doc).map((node) => node.checksum);
    const first = nodes(doc)[0]!.id;
    await doc.batch([{ action: 'replace', target: first, text: 'x' }] as never, { dryRun: true });
    await doc.batch([{ action: 'replace', target: first, text: 'x' }, { action: 'replace', target: 'no-such-id', text: 'y' }] as never).catch(() => undefined);
    expect(nodes(doc).map((node) => node.checksum)).toEqual(before);
    expect(stale(doc)).toEqual([]);
  });
});
