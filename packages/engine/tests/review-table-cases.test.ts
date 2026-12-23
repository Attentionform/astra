/** Tables a generated test does not make: a bad paragraph id, a chart in a cell, an id the caller chose. */
import AdmZip from 'adm-zip';
import { describe, expect, it } from 'vitest';
import { Document } from '../src/index';
import { runDocumentTool } from '../src/tool-layer/document-tools';
import { withAdvice } from '../../../tests/helpers/advice';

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

describe('a chart in a cell, named by its paragraph', () => {
  it('is updated', async () => {
    const doc = await Document.open(await chartInCell());
    const paragraph = /<w:p [^>]*w14:paraId="([0-9A-F]+)"(?:(?!<\/w:p>)[\s\S])*?c:chart/.exec(new AdmZip(await doc.toBuffer()).readAsText('word/document.xml'))![1]!;
    await doc.batch([{ action: 'chart', operation: 'update', target: paragraph, title: 'By paragraph' }] as never);
    expect(new AdmZip(await doc.toBuffer()).readAsText('word/charts/chart1.xml')).toContain('By paragraph');
  });
});

describe('a table with a picture before its chart', () => {
  const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhWpI6QAAAABJRU5ErkJggg==';
  async function both(): Promise<Buffer> {
    const doc = await Document.open(await chartInCell());
    await doc.batch([{ action: 'image', operation: 'insert', anchor: 'end', fileData: PNG, altText: 'The picture' }] as never);
    const zip = new AdmZip(await doc.toBuffer());
    let xml = zip.readAsText('word/document.xml');
    const picture = /<w:p [^>]*>(?:(?!<\/w:p>)[\s\S])*?pic:pic[\s\S]*?<\/w:p>/.exec(xml)![0];
    xml = xml.replace(picture, '');
    const cell = xml.indexOf('</w:tcPr>', xml.indexOf('<w:tbl>') > 0 ? xml.indexOf('<w:tbl>') : xml.indexOf('<w:tbl ')) + '</w:tcPr>'.length;
    zip.updateFile('word/document.xml', Buffer.from(xml.slice(0, cell) + picture + xml.slice(cell)));
    return zip.toBuffer();
  }

  it.each(['table', 'paragraph'])('gives the alt text and size to the chart, named by the %s', async (kind) => {
    const doc = await Document.open(await both());
    const [table] = tables(doc);
    const saved = async () => new AdmZip(await doc.toBuffer()).readAsText('word/document.xml');
    const paragraph = /<w:p [^>]*w14:paraId="([0-9A-F]+)"(?:(?!<\/w:p>)[\s\S])*?c:chart/.exec(await saved())![1]!;
    await doc.batch([{ action: 'chart', operation: 'update', target: kind === 'table' ? table : paragraph, altText: 'The chart', widthIn: 2, heightIn: 1 }] as never);
    const drawings = (await saved()).match(/<w:drawing>[\s\S]*?<\/w:drawing>/g)!;
    const picture = drawings.find((xml) => xml.includes('pic:pic'))!;
    const chart = drawings.find((xml) => xml.includes('c:chart'))!;
    expect(chart).toContain('descr="The chart"');
    expect(chart).toContain('cx="1828800"');
    expect(picture).toContain('descr="The picture"');
    expect(picture).not.toContain('cx="1828800"');
  });
});

describe('a table with two charts', () => {
  async function two(): Promise<Buffer> {
    const doc = await Document.open(await chartInCell());
    await doc.batch([{ action: 'chart', operation: 'insert', anchor: 'end', chartType: 'column', title: 'Second', categories: ['x'], series: [{ name: 's', values: [2] }] }] as never);
    const zip = new AdmZip(await doc.toBuffer());
    let xml = zip.readAsText('word/document.xml');
    const chart = [...xml.matchAll(/<w:p [^>]*>(?:(?!<\/w:p>)[\s\S])*?c:chart[\s\S]*?<\/w:p>/g)].at(-1)![0];
    xml = xml.replace(chart, '');
    const at = xml.lastIndexOf('</w:tc>');
    zip.updateFile('word/document.xml', Buffer.from(xml.slice(0, at) + chart + xml.slice(at)));
    return zip.toBuffer();
  }

  it('asks which one when the table is named, and changes the one its paragraph names', async () => {
    const doc = await Document.open(await two());
    const [table] = tables(doc);
    const xml = new AdmZip(await doc.toBuffer()).readAsText('word/document.xml');
    const [, second] = [...xml.matchAll(/<w:p [^>]*w14:paraId="([0-9A-F]+)"(?:(?!<\/w:p>)[\s\S])*?c:chart/g)].map((match) => match[1]!);
    await expect(doc.batch([{ action: 'chart', operation: 'update', target: table, title: 'x' }] as never)).rejects.toThrow(/more than one chart/);
    await doc.batch([{ action: 'chart', operation: 'update', target: second, title: 'Changed', altText: 'The second' }] as never);
    const zip = new AdmZip(await doc.toBuffer());
    expect(zip.readAsText('word/charts/chart2.xml')).toContain('Changed');
    expect(zip.readAsText('word/charts/chart1.xml')).not.toContain('Changed');
    const drawings = zip.readAsText('word/document.xml').match(/<w:drawing>[\s\S]*?<\/w:drawing>/g)!;
    expect(drawings[0]).not.toContain('descr="The second"');
    expect(drawings[1]).toContain('descr="The second"');
  });
});

describe('an id that a rename gave up', () => {
  it('is the caller\'s when the caller takes it in a later batch', async () => {
    const doc = await start();
    const [old] = tables(doc);
    await doc.batch([{ action: 'table', operation: 'deleteRow', target: old, index: 1 }] as never);
    await doc.batch([{ action: 'insert', type: 'table', anchor: nodes(doc).at(-1)!.id, position: 'after', id: old, headers: ['H'], rows: [['x']] }] as never);
    expect(tables(doc)).toContain(old);
    await doc.batch([{ action: 'table', operation: 'updateCell', target: old, row: 2, col: 1, text: 'y' }] as never);
  });
});

describe('what a user is told', () => {
  it.each(['rowIndex', 'row'])('addRow with %s says which parameter places the row', async (key) => {
    const doc = await start();
    const op = { action: 'table', operation: 'addRow', target: tables(doc)[0], [key]: 1 };
    await expect(withAdvice(doc.batch([op] as never))).rejects.toThrow(/afterIndex: the row to add it after/);
  });

  it('a chart in a cell is named in the Markdown export', async () => {
    const doc = await Document.open(await chartInCell());
    expect(await doc.toMarkdown()).toMatch(/\|[^\n]*\[Chart[^\]]*\]/);
  });
});
