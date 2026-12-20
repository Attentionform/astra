/** What the model says after an operation, or after a dry run, is what the file holds. */
import { describe, expect, it } from 'vitest';
import { Document } from '../src/index';

type Doc = Awaited<ReturnType<typeof Document.create>>;
const nodes = (doc: Doc) => doc.ast.sections.flatMap((section) => section.nodes);
const reopen = async (doc: Doc) => Document.open(await doc.toBuffer());

/** Three sections, each with a header of its own. */
async function threeHeaders(): Promise<Doc> {
  const doc = await Document.create({ markdown: 'one\n\ntwo\n\nthree\n' });
  const [one, two] = nodes(doc).map((n) => n.id);
  await doc.batch([
    { action: 'insert', type: 'sectionBreak', anchor: one, position: 'after' },
    { action: 'insert', type: 'sectionBreak', anchor: two, position: 'after' },
  ] as never);
  
  await doc.batch([1, 2, 3].map((sectionIndex) => ({ action: 'headerFooter', operation: 'set', targetType: 'header', sectionIndex, text: `HEAD ${sectionIndex}` })) as never);
  return reopen(doc);
}

describe('the header text of the model', () => {
  it('is the header of the first section', async () => {
    expect((await threeHeaders()).ast.metadata.headerText).toBe('HEAD 1');
  });

  it('is as before after a dry run and after a failed batch', async () => {
    const doc = await threeHeaders();
    const before = doc.ast.metadata.headerText;
    const remove = { action: 'delete', target: doc.ast.sections[0].nodes.at(-1)!.id };
    await doc.batch([remove] as never, { dryRun: true });
    expect(doc.ast.metadata.headerText).toBe(before);
    await expect(doc.batch([remove, { action: 'replace', target: 'nothing', text: 'x' }] as never)).rejects.toThrow();
    expect(doc.ast.metadata.headerText).toBe(before);
    expect((await reopen(doc)).ast.metadata.headerText).toBe(before);
  });
});

describe('a chart that was given no data', () => {
  const facts = (doc: Doc) => nodes(doc).filter((n) => n.type.startsWith('chart')).map((n) => ({
    text: n.metadata.text,
    title: n.metadata.chartData?.title,
    categories: n.metadata.chartData?.categories,
    series: (n.metadata.chartData?.series as Array<{ name: string; values: number[] }>).map(({ name, values }) => ({ name, values })),
  }));

  it.each(['column', 'bar3D'])('is reported with the data the file holds and no title of its own: %s', async (chartType) => {
    const doc = await Document.create({ markdown: 'one\n' });
    await doc.batch([{ action: 'chart', operation: 'insert', anchor: 'end', chartType, categories: ['A', 'B'], series: [{ name: 'S', values: [1, 2] }] }] as never);
    expect(facts(doc)).toEqual(facts(await reopen(doc)));
  });
});
