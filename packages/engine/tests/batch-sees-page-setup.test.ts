/** When a section break goes away, the page settings that apply from then on are those of the file, inside a batch and after it. */
import AdmZip from 'adm-zip';
import { describe, expect, it } from 'vitest';
import { Document } from '../src/index';

type Doc = Awaited<ReturnType<typeof Document.create>>;
type Side = { orientation: 'portrait' | 'landscape'; columns?: number };

/** Two sections: 'First.' then 'Second.', each with its own page settings. */
async function start(first: Side, second: Side): Promise<Doc> {
  const doc = await Document.create({ markdown: 'First.\n\nSecond.\n' });
  const [, b] = doc.ast.sections[0]!.nodes;
  await doc.batch([{ action: 'section', operation: 'split', target: b!.id }] as never);
  for (const [sectionIndex, side] of [first, second].entries()) {
    await doc.batch([{ action: 'pageSetup', sectionIndex: sectionIndex + 1, orientation: side.orientation }] as never);
    if (side.columns) await doc.batch([{ action: 'section', operation: 'setColumns', sectionIndex: sectionIndex + 1, columns: side.columns }] as never);
  }
  return Document.open(await doc.toBuffer());
}

const setups = (doc: Doc) => doc.ast.sections.map((section) => JSON.stringify(Object.entries(section.pageSetup ?? {}).sort()));
const tableWidth = async (doc: Doc) => /<w:tblW w:w="(\d+)"/.exec(new AdmZip(await doc.toBuffer()).readAsText('word/document.xml'))?.[1];

const table = { action: 'insert', type: 'table', anchor: 'end', position: 'after', width: 'page', headers: ['H'], rows: [['x']] };
const removals: Array<[string, (doc: Doc) => object]> = [
  ['section merge', () => ({ action: 'section', operation: 'merge', sectionIndex: 1 })],
  ['delete of the break paragraph', (doc) => ({ action: 'delete', target: doc.ast.sections[0]!.nodes.at(-1)!.id })],
];
const layouts: Array<[string, Side, Side]> = [
  ['portrait then landscape', { orientation: 'portrait' }, { orientation: 'landscape' }],
  ['landscape then portrait', { orientation: 'landscape' }, { orientation: 'portrait' }],
  ['two columns then one', { orientation: 'portrait', columns: 2 }, { orientation: 'portrait' }],
];

describe.each(removals)('after a %s', (_name, removal) => {
  it.each(layouts)('the model has the page settings of the file: %s', async (_layout, first, second) => {
    const doc = await start(first, second);
    await doc.batch([removal(doc)] as never);
    expect(setups(doc)).toEqual(setups(await Document.open(await doc.toBuffer())));
  });

  it.each(layouts)('the next operation of the same batch sees them: %s', async (_layout, first, second) => {
    const together = await start(first, second);
    await together.batch([removal(together), table] as never);
    const apart = await start(first, second);
    await apart.batch([removal(apart)] as never);
    const reopened = await Document.open(await apart.toBuffer());
    await reopened.batch([table] as never);
    expect(await tableWidth(together)).toBe(await tableWidth(reopened));
  });
});
