// A batch of body edits does not list the sections of the whole document once for every operation.
import { afterEach, describe, expect, it, vi } from 'vitest';
import { Document, DocxParser } from '../../packages/engine/src/index';

afterEach(() => vi.restoreAllMocks());

const listings = async (operations: (ids: string[]) => unknown[]): Promise<number> => {
  const doc = await Document.create({ markdown: Array.from({ length: 30 }, (_, i) => `Paragraph ${i}.`).join('\n\n') });
  const ids = doc.ast.sections.flatMap((s) => s.nodes.map((n) => n.id));
  const spy = vi.spyOn(DocxParser.prototype, 'getSectPrElements');
  await doc.batch(operations(ids) as never);
  return spy.mock.calls.length;
};

describe('the cost of a batch', () => {
  it('does not grow with a section listing for each operation', async () => {
    const replaces = (count: number) => (ids: string[]) => ids.slice(0, count).map((target) => ({ action: 'replace', target, text: 'x' }));
    const one = await listings(replaces(1));
    vi.restoreAllMocks();
    const twenty = await listings(replaces(20));
    expect(twenty).toBe(one);
  });

  it('still follows even pages when an operation writes and removes an even-page header', async () => {
    const doc = await Document.create({ markdown: 'Text.\n' });
    const evenOn = () => (doc as never as { _parser: DocxParser })._parser.getZipAdapter().readText('word/settings.xml').includes('w:evenAndOddHeaders');
    await doc.batch([{ action: 'headerFooter', operation: 'set', targetType: 'header', pageType: 'even', text: 'Even' }] as never);
    expect(evenOn()).toBe(true);
    await doc.batch([{ action: 'headerFooter', operation: 'remove', targetType: 'header', pageType: 'even' }] as never);
    expect(evenOn()).toBe(false);
  });
});
