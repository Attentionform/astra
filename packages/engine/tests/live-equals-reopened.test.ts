/** After any edit, what the model holds about each block is what a reader of the saved file finds, and a changed block has a new version. */
import { XMLSerializer } from '@xmldom/xmldom';
import { describe, expect, it } from 'vitest';
import { Document } from '../src/index';

type Doc = Awaited<ReturnType<typeof Document.create>>;
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhWpI6QAAAABJRU5ErkJggg==';
const nodes = (doc: Doc) => doc.ast.sections.flatMap((section) => section.nodes);

/** A value as text; absent, false, '' and an empty list read the same. */
function stable(value: unknown): string {
  if (value === undefined || value === null || value === false || value === '') return '';
  if (Array.isArray(value)) return value.length === 0 ? '' : `[${value.map(stable).join(',')}]`;
  if (typeof value === 'object') {
    const record = value as Record<string, unknown>;
    return `{${Object.keys(record).sort().filter((key) => stable(record[key]) !== '').map((key) => `${key}:${stable(record[key])}`).join(',')}}`;
  }
  return JSON.stringify(value);
}
const facts = (doc: Doc) => nodes(doc).map((node) => `${node.type} ${stable(node.metadata)}`);
const snapshot = (doc: Doc) => new Map(nodes(doc).map((node) => [node.id, { version: node.version, xml: new XMLSerializer().serializeToString(node.xml as never) }]));

async function start(): Promise<Doc> {
  const doc = await Document.create({ markdown: '# One\n\nwords\n\n| A | B |\n|---|---|\n| c | d |\n\nend\n' });
  return Document.open(await doc.toBuffer());
}
const ids = (doc: Doc) => nodes(doc).map((node) => node.id);

const edits: Array<[string, (doc: Doc) => object[]]> = [
  ['replace', (doc) => [{ action: 'replace', target: ids(doc)[1], text: 'other words' }]],
  ['chart with colours', () => [{ action: 'chart', operation: 'insert', anchor: 'end', chartType: 'column', title: 'T', categories: ['x'], series: [{ name: 's', values: [1], color: 'FF0000' }] }]],
  ['3D chart', () => [{ action: 'chart', operation: 'insert', anchor: 'end', chartType: 'column3D', title: 'T', categories: ['x'], series: [{ name: 's', values: [1] }] }]],
  ['table caption above', (doc) => [{ action: 'table', operation: 'setCaption', target: ids(doc)[2], captionText: 'Cap', captionPosition: 'above' }]],
  ['table of contents', (doc) => [{ action: 'field', operation: 'insertTOC', anchor: ids(doc)[0] }]],
  ['header', () => [{ action: 'headerFooter', operation: 'set', targetType: 'header', text: 'H' }]],
  ['picture', () => [{ action: 'image', operation: 'insert', anchor: 'end', fileData: PNG }]],
  ['section break', (doc) => [{ action: 'insert', type: 'sectionBreak', anchor: ids(doc)[1], position: 'after' }]],
  ['table at the end', () => [{ action: 'insert', type: 'table', anchor: 'end', position: 'after', headers: ['H'], rows: [['x']] }]],
  ['footnote', (doc) => [{ action: 'footnote', anchor: ids(doc)[1], text: 'note' }]],
];

describe('the model after an edit', () => {
  it.each(edits)('holds what the reopened file holds: %s', async (_name, edit) => {
    const doc = await start();
    await doc.batch(edit(doc) as never);
    expect(facts(doc)).toEqual(facts(await Document.open(await doc.toBuffer())));
  });

  it.each(edits)('gives every block whose XML changed a new version: %s', async (_name, edit) => {
    const doc = await start();
    const before = snapshot(doc);
    await doc.batch(edit(doc) as never);
    const after = snapshot(doc);
    const unversioned = [...after].filter(([id, now]) => before.has(id) && before.get(id)!.xml !== now.xml && before.get(id)!.version === now.version).map(([id]) => id);
    expect(unversioned).toEqual([]);
  });
});
