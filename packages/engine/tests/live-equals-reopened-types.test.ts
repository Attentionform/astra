/** A block has the same `type` while the document is open as after it is saved and opened again. */
import { describe, expect, it } from 'vitest';
import { Document } from '../src/index';

const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const math = '<m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath>';
const displayed = `<w:p ${W} ${M}><m:oMathPara>${math}</m:oMathPara></w:p>`;
const inSentence = `<w:p ${W} ${M}><w:r><w:t>Let </w:t></w:r>${math}</w:p>`;
const alone = `<w:p ${W} ${M}>${math}</w:p>`;
const words = `<w:p ${W}><w:r><w:t>Plain words</w:t></w:r></w:p>`;

const nodes = (doc: Document) => doc.ast.sections.flatMap((section) => section.nodes);

async function start(markdown = 'First.\n\nLast.\n') {
  const doc = await Document.create({ markdown });
  return { doc, first: nodes(doc)[0]!.id };
}

async function sameAfterSaving(doc: Document): Promise<string[]> {
  const live = nodes(doc).map((n) => n.type);
  const reopened = await Document.open(await doc.toBuffer());
  expect(nodes(reopened).map((n) => n.type)).toEqual(live);
  return live;
}

describe('the type of a block, live and after reopening', () => {
  it.each([
    ['a displayed equation', displayed, 'equation'],
    ['a paragraph that is only math', alone, 'equation'],
    ['a formula inside a sentence', inSentence, 'paragraph'],
    ['plain words', words, 'paragraph'],
  ])('inserted as XML: %s', async (_name, xml, type) => {
    const { doc, first } = await start();
    await doc.batch([{ action: 'insert', type: 'xml', anchor: first, position: 'after', xml }] as never);
    expect((await sameAfterSaving(doc))[1]).toBe(type);
  });

  it('follows an edit that takes the words away from beside a formula', async () => {
    const { doc, first } = await start();
    await doc.batch([{ action: 'insert', type: 'xml', anchor: first, position: 'after', xml: inSentence }] as never);
    await doc.batch([{ action: 'replace', target: nodes(doc)[1]!.id, find: 'Let ', text: '' }] as never);
    expect((await sameAfterSaving(doc))[1]).toBe('equation');
  });

  it('keeps the kind of a chart that is edited', async () => {
    const { doc, first } = await start();
    await doc.batch([{ action: 'chart', operation: 'insert', anchor: first, position: 'after', chartType: 'bar3D', title: 'Sales', categories: ['A'], series: [{ name: 'S', values: [1] }] }] as never);
    const chart = nodes(doc)[1]!;
    await doc.batch([{ action: 'chart', operation: 'update', target: chart.id, title: 'Sales again', categories: ['A'], series: [{ name: 'S', values: [2] }] }] as never);
    expect((await sameAfterSaving(doc))[1]).toBe('chart3d');
  });
});
