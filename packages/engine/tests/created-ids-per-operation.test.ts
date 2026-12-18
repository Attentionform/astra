/** A batch says which operation made which block, so that the next call edits the right one. */
import { describe, expect, it } from 'vitest';
import { Document } from '../src/index';
import { attributeCreatedIds } from '../src/tool-layer/lib/mcp/diff';

async function start(): Promise<{ doc: Document; first: string; last: string }> {
  const doc = await Document.create({ markdown: '# Heading\n\nFirst.\n\nLast.\n' });
  const id = (text: string): string => doc.ast.sections[0].nodes.find((n) => n.metadata.text === text)!.id;
  return { doc, first: id('First.'), last: id('Last.') };
}

const texts = (doc: Document, ids: string[]): string[] => ids.map((id) => doc.ast.sections.flatMap((s) => s.nodes).find((n) => n.id === id)!.metadata.text);

describe('the blocks each operation made', () => {
  it('are its own when the operations run against the order of the document', async () => {
    const { doc, first, last } = await start();
    const result = await doc.batch([
      { action: 'insert', type: 'paragraph', anchor: last, position: 'after', text: 'after last' },
      { action: 'insert', type: 'paragraph', anchor: first, position: 'after', text: 'after first' },
    ] as never);
    expect(result.createdByOperation.map((ids) => texts(doc, ids))).toEqual([['after last'], ['after first']]);
  });

  it('keep the caller\'s order of operations with sequential: false', async () => {
    const { doc, first, last } = await start();
    const result = await doc.batch([
      { action: 'insert', type: 'paragraph', anchor: first, position: 'after', text: 'one' },
      { action: 'replace', target: first, text: 'Changed.' },
      { action: 'insert', type: 'paragraph', anchor: last, position: 'after', text: 'two' },
    ] as never, { sequential: false });
    expect(result.createdByOperation.map((ids) => texts(doc, ids))).toEqual([['one'], [], ['two']]);
  });

  it('count every block of an operation that makes several, and none for one that makes none', async () => {
    const { doc, first } = await start();
    const result = await doc.batch([
      { action: 'insert', type: 'sectionBreak', anchor: first, position: 'after' },
      { action: 'callout', anchor: first, position: 'after', title: 'Check', text: 'body' },
      { action: 'field', operation: 'insertTOC', anchor: first, position: 'before' },
      { action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'x' },
    ] as never);
    const [breakIds, callout, contents, footer] = result.createdByOperation;
    const node = (id: string) => doc.ast.sections.flatMap((s) => s.nodes).find((n) => n.id === id)!;
    expect(breakIds!.map((id) => node(id).type)).toEqual(['paragraph']);
    expect(callout!.map((id) => node(id).type)).toEqual(['table']);
    expect(contents!.map((id) => node(id).metadata.namedStyle)[0]).toBe('TOCHeading');
    expect(footer).toEqual([]);
  });

  it('a block that a later operation of the batch deleted is not listed', async () => {
    const { doc, first } = await start();
    const result = await doc.batch([
      { action: 'insert', type: 'paragraph', anchor: first, position: 'after', text: 'short lived', id: 'temp' },
      { action: 'delete', target: 'temp' },
    ] as never);
    expect(result.createdByOperation).toEqual([[], []]);
  });

  it('are none for a dry run or a failed batch, which change nothing', async () => {
    const { doc, first } = await start();
    const insert = { action: 'insert', type: 'paragraph', anchor: first, position: 'after', text: 'x' };
    const dry = await doc.batch([insert] as never, { dryRun: true });
    expect(dry.createdByOperation).toEqual([[]]);
    const failed = await doc.batch([insert, { action: 'delete', target: 'no-such-block', strict: true }] as never, { sequential: false }).catch((error: unknown) => error);
    expect((failed as { result: { createdByOperation: string[][] } }).result.createdByOperation).toEqual([[], []]);
  });

  it('the tool results report exactly these, under the ids asked for', () => {
    expect(attributeCreatedIds(['insert', 'replace'], [['b'], []], ['a', 'b'])).toEqual([
      { index: 0, action: 'insert', createdNodeIds: ['b'] },
      { index: 1, action: 'replace', createdNodeIds: [] },
    ]);
  });
});
