/** An `anchor` that names no block of the body is refused. Adding at the end instead would report success for content in the wrong place. */
import AdmZip from 'adm-zip';
import { describe, expect, it } from 'vitest';
import { Document } from '../src/index';

const bar = { chartType: 'bar', title: 'Sales', categories: ['A'], series: [{ name: 'S', values: [1] }] };

const operations: Array<[string, (anchor: string) => Record<string, unknown>]> = [
  ['chart after', (anchor) => ({ action: 'chart', operation: 'insert', anchor, position: 'after', ...bar })],
  ['chart before', (anchor) => ({ action: 'chart', operation: 'insert', anchor, position: 'before', ...bar })],
  ['3D chart', (anchor) => ({ action: 'chart', operation: 'insert', anchor, position: 'after', ...bar, chartType: 'bar3D' })],
  ['callout', (anchor) => ({ action: 'callout', anchor, position: 'after', title: 'Note', text: 'body' })],
  ['table of contents', (anchor) => ({ action: 'field', operation: 'insertTOC', anchor })],
  ['word count', (anchor) => ({ action: 'field', operation: 'insertWordCount', anchor })],
  ['page number', (anchor) => ({ action: 'field', operation: 'insertPageNumber', anchor })],
];

async function start(): Promise<{ bytes: Buffer; cellParagraph: string; headerParagraph: string }> {
  const doc = await Document.create({ markdown: '# Title\n\n| A | B |\n|---|---|\n| one | two |\n\nAfter.\n' });
  await doc.batch([{ action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Head' }] as never);
  const bytes = await doc.toBuffer();
  const zip = new AdmZip(bytes);
  const cellParagraph = /<w:tbl>[\s\S]*?w14:paraId="([0-9A-F]{8})"/.exec(zip.readAsText('word/document.xml'))![1]!;
  const headerParagraph = /w14:paraId="([0-9A-F]{8})"/.exec(zip.readAsText('word/header1.xml'))![1]!;
  return { bytes, cellParagraph, headerParagraph };
}

const body = async (doc: Document): Promise<string> => new AdmZip(await doc.toBuffer()).readAsText('word/document.xml');

describe.each(operations)('%s with an anchor that names no block of the body', (_name, operation) => {
  it.each(['an id that is not there', 'a paragraph of a table cell', 'a paragraph of the header'])('is refused for %s and changes nothing', async (which) => {
    const { bytes, cellParagraph, headerParagraph } = await start();
    const anchor = which === 'an id that is not there' ? 'no-such-id' : which === 'a paragraph of a table cell' ? cellParagraph : headerParagraph;
    const doc = await Document.open(bytes);
    const before = await body(doc);
    await expect(doc.batch([operation(anchor)] as never)).rejects.toThrow(`Anchor node '${anchor}' not found`);
    expect(await body(doc)).toBe(before);
  });
});

describe('an anchor that names a block', () => {
  it.each(operations)('%s still goes there', async (_name, operation) => {
    const { bytes } = await start();
    const doc = await Document.open(bytes);
    const title = doc.ast.sections[0]!.nodes[0]!.id;
    const count = doc.ast.sections[0]!.nodes.length;
    await doc.batch([operation(title)] as never);
    expect(doc.ast.sections[0]!.nodes.length).toBeGreaterThan(count);
  });
});
