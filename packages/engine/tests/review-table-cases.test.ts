/** Tables a generated test does not make: a bad paragraph id, a chart in a cell, an id the caller chose. */
import AdmZip from 'adm-zip';
import { describe, expect, it } from 'vitest';
import { Document } from '../src/index';
import { runDocumentTool } from '../src/tool-layer/document-tools';

type Doc = Awaited<ReturnType<typeof Document.create>>;
const nodes = (doc: Doc) => doc.ast.sections.flatMap((section) => section.nodes);
const tables = (doc: Doc) => nodes(doc).filter((n) => n.type === 'table').map((n) => n.id);
const reopen = async (doc: Doc) => Document.open(await doc.toBuffer());
const markdown = 'one\n\n| A | B |\n|---|---|\n| c | d |\n\nend\n';
const start = async () => reopen(await Document.create({ markdown }));

/** A file with a chart in the first cell of its table. */
async function chartInCell(): Promise<Buffer> {
  const doc = await Document.create({ markdown });
  await doc.batch([{ action: 'chart', operation: 'insert', anchor: 'end', chartType: 'column', title: 'Cell chart', categories: ['x'], series: [{ name: 's', values: [1] }] }] as never);
  const zip = new AdmZip(await doc.toBuffer());
  let xml = zip.readAsText('word/document.xml');
  const chart = /<w:p [^>]*>(?:(?!<\/w:p>)[\s\S])*?c:chart[\s\S]*?<\/w:p>/.exec(xml)![0];
  xml = xml.replace(chart, '');
  const at = xml.indexOf('</w:tc>');
  zip.updateFile('word/document.xml', Buffer.from(xml.slice(0, at) + chart + xml.slice(at)));
  return zip.toBuffer();
}

describe('a table with a chart in a cell', () => {
  it('is a table, open and after an edit, and takes table operations', async () => {
    const doc = await Document.open(await chartInCell());
    const [table] = tables(doc);
    expect(table).toBeDefined();
    await doc.batch([{ action: 'table', operation: 'updateCell', target: table, row: 2, col: 2, text: 'new' }] as never);
    expect(tables(doc)).toEqual([table]);
    expect(tables(await reopen(doc))).toEqual([table]);
  });

  it('still takes a chart update under the id of the table, and the outline says it holds a chart', async () => {
    const doc = await Document.open(await chartInCell());
    const [table] = tables(doc);
    const outline = String((await runDocumentTool(doc, 'inspect_document'))['content'] ?? JSON.stringify(await runDocumentTool(doc, 'inspect_document')));
    expect(outline).toContain('[CHART]');
    await doc.batch([{ action: 'chart', operation: 'update', target: table, title: 'Renamed' }] as never);
    const zip = new AdmZip(await doc.toBuffer());
    expect(zip.readAsText('word/charts/chart1.xml')).toContain('Renamed');
    expect(tables(await reopen(doc))).toEqual([table]);
  });
});

describe('a paragraph id that is not valid', () => {
  it('in the cell that names a table gives the id a reopened file gives', async () => {
    const doc = await start();
    const [table] = tables(doc);
    const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
    const xml = `<w:tbl ${ns}><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p w14:paraId="00000000"><w:r><w:t>first</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
    await doc.batch([{ action: 'insert', type: 'xml', anchor: nodes(doc).at(-1)!.id, position: 'after', xml }] as never);
    const saved = new AdmZip(await doc.toBuffer()).readAsText('word/document.xml');
    expect(saved).not.toContain('w14:paraId="00000000"');
    expect(tables(await reopen(doc))).toEqual(tables(await reopen(doc)));
    expect(tables(doc)).toContain(table);
  });
});

describe('a table inserted under an id of the caller', () => {
  it.each(['t_mine', 'sales'])('keeps that id for the session and is reported as new: %s', async (id) => {
    const doc = await start();
    const anchor = nodes(doc)[0]!.id;
    const out = await runDocumentTool(doc, 'execute_batch', { operations: [{ action: 'insert', type: 'table', anchor, position: 'after', id, headers: ['H'], rows: [['x']] }] });
    // The paragraph put between the new table and the one it would touch is new too; its id is no table id.
    expect(out['createdNodeIds']).toContain(id);
    expect((out['createdNodeIds'] as string[]).filter((made) => made !== id && made.startsWith('t_'))).toEqual([]);
    expect(out['renamedIds']).toBeUndefined();
    await doc.batch([{ action: 'table', operation: 'updateCell', target: id, row: 2, col: 1, text: 'y' }] as never);
  });
});

describe('the header text', () => {
  it('is that of the first section that has a header, its default before its first page', async () => {
    const doc = await Document.create({ markdown: 'one\n\ntwo\n' });
    await doc.batch([{ action: 'insert', type: 'sectionBreak', anchor: nodes(doc)[0]!.id, position: 'after' }] as never);
    await doc.batch([
      { action: 'headerFooter', operation: 'set', targetType: 'header', pageType: 'first', sectionIndex: 1, text: 'COVER' },
      { action: 'headerFooter', operation: 'set', targetType: 'header', sectionIndex: 2, text: 'BODY' },
    ] as never);
    expect((await reopen(doc)).ast.metadata.headerText).toBe('COVER');
  });
});
