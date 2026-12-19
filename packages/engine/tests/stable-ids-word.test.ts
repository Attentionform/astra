import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DOMParser } from '../src/ooxml/dom-parser';
import { stampWordIds } from '../src/ooxml/word-ids';
import { SECTION_SHAPES } from '../../../tests/helpers/section-docs';
import { Document, DocxParser, OperationEngine, type Operation } from '../src';
const TEMPLATES = ['report', 'proposal', 'technical-spec', 'research-paper', 'memo', 'letter', 'invoice', 'newsletter', 'novel'] as const;

// Word renews every paragraph id of a document when one paragraph, table row or drawing, in any part, has no id of its own. Ids an agent
// kept are then dead.

const story = /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/;
const parts = (buf: Uint8Array): [string, string][] =>
  new AdmZip(Buffer.from(buf)).getEntries().filter((e) => story.test(e.entryName)).map((e) => [e.entryName, e.getData().toString('utf8')]);
const rowIds = (buf: Uint8Array): (string | null)[] =>
  parts(buf).flatMap(([, xml]) => [...xml.matchAll(/<w:tr(?=[ />])[^>]*>/g)].map((m) => /w14:paraId="([0-9A-F]{8})"/.exec(m[0])?.[1] ?? null));
const allIds = (buf: Uint8Array): string[] => parts(buf).flatMap(([, xml]) => [...xml.matchAll(/w14:paraId="([0-9A-F]{8})"/g)].map((m) => m[1]));

/** Every paragraph, row and drawing of the file that has no id of its own, by part. */
const unnamed = (buf: Uint8Array): string[] => parts(buf).flatMap(([name, xml]) => [
  ...[...xml.matchAll(/<w:(?:p|tr)(?=[\s/>])[^>]*>/g)].filter((m) => !/\sw14:paraId="/.test(m[0])),
  ...[...xml.matchAll(/<wp:(?:inline|anchor)(?=[\s/>])[^>]*>/g)].filter((m) => !/\swp14:anchorId="/.test(m[0]) || !/\swp14:editId="/.test(m[0])),
].map((m) => `${name} ${m[0]}`));

function expectRowsNamed(buf: Uint8Array, atLeast = 1): void {
  const rows = rowIds(buf);
  expect(rows.length).toBeGreaterThanOrEqual(atLeast);
  expect(unnamed(buf)).toEqual([]);
  const ids = allIds(buf);
  expect(ids.length - new Set(ids).size).toBe(0);
}

const table: Operation = { action: 'insert', type: 'table', anchor: 'end', position: 'after', rows: [['a', 'b'], ['1', '2']] } as Operation;
const cellsOf = async (doc: Document): Promise<string[][]> =>
  (await doc.inspect()).split('\n').map((l) => l.split(' | ')).filter((c) => c.length > 4 && c[0] !== 'ID' && c[0] !== '---');
const tableId = async (doc: Document): Promise<string> => (await cellsOf(doc)).filter((c) => /^(t_|_bk)/.test(c[0])).pop()![0];

/** The same file, as a program that writes no row ids would make it. */
function withoutRowIds(buf: Uint8Array): Buffer {
  const zip = new AdmZip(Buffer.from(buf));
  const xml = zip.readAsText('word/document.xml').replace(/<w:tr [^>]*>/g, '<w:tr>');
  zip.updateFile('word/document.xml', Buffer.from(xml, 'utf8'));
  return zip.toBuffer();
}

describe('every paragraph, row and drawing has an id of its own', () => {
  it.each([...TEMPLATES])('%s: a new document from the template', async (template) => {
    const buf = await (await Document.create({ template })).toBuffer();
    expect(unnamed(buf)).toEqual([]);
  });

  it('pictures, a chart and a shape, in the body and in a header', async () => {
    const doc = await Document.create({ markdown: 'Text.\n' });
    await doc.batch([
      { action: 'image', operation: 'insert', anchor: 'end', position: 'after', sample: 'logo' } as Operation,
      { action: 'chart', operation: 'insert', anchor: 'end', position: 'after', chartType: 'column', title: 'T', categories: ['A'], series: [{ name: 'S', values: [1] }] } as Operation,
      { action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Head' } as Operation,
      { action: 'image', operation: 'insert', anchor: 'end', position: 'after', target: 'header', sample: 'logo' } as Operation,
      { action: 'watermark', text: 'DRAFT' } as Operation,
    ]);
    expect(unnamed(await doc.toBuffer())).toEqual([]);
  });

  it.each(['footnote', 'endnote'] as const)('a new %s: every paragraph of the notes part', async (kind) => {
    const doc = await Document.create({ markdown: 'Text to note.\n' });
    const first = (await cellsOf(doc))[0][0];
    await doc.batch([{ action: kind, operation: 'insert', anchor: first, text: 'A note.' } as Operation]);
    const buf = await doc.toBuffer();
    expect(parts(buf).map(([name]) => name)).toContain(`word/${kind}s.xml`);
    expect(unnamed(buf)).toEqual([]);
  });

  it('a composed table, an inserted table, an added row and a split cell', async () => {
    const doc = await Document.create({ markdown: 'Text.\n\n| A | B |\n|---|---|\n| 1 | 2 |\n' });
    expectRowsNamed(await doc.toBuffer(), 2);
    await doc.batch([table]);
    const id = await tableId(doc);
    await doc.batch([{ action: 'table', operation: 'addRow', target: id } as Operation]);
    await doc.batch([{ action: 'table', operation: 'splitCell', target: id, rowIndex: 1, colIndex: 1, columns: 2 } as Operation]);
    expectRowsNamed(await doc.toBuffer(), 5);
  });

  it('a table in a header', async () => {
    const doc = await Document.create({ markdown: 'Text.\n' });
    await doc.batch([{ action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Head' } as Operation]);
    await doc.batch([{ action: 'insert', type: 'table', anchor: 'end', position: 'after', target: 'header', rows: [['h1', 'h2']] } as Operation]);
    expectRowsNamed(await doc.toBuffer(), 1);
  });

  it('a file of another program gets row ids with its first edit, the same on every save', async () => {
    const made = await Document.create({ markdown: 'Text.\n\n| A | B |\n|---|---|\n| 1 | 2 |\n' });
    const foreign = withoutRowIds(await made.toBuffer());
    const doc = await Document.open(foreign);
    await doc.batch([{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'More.' } as Operation]);
    const first = await doc.toBuffer();
    expectRowsNamed(first, 2);
    expect(rowIds(await doc.toBuffer())).toEqual(rowIds(first));
  });

  it('a save with no edit keeps a file without row ids as it was', async () => {
    const made = await Document.create({ markdown: '| A |\n|---|\n| 1 |\n' });
    const foreign = withoutRowIds(await made.toBuffer());
    const saved = await (await Document.open(foreign)).toBuffer();
    expect(new AdmZip(Buffer.from(saved)).readAsText('word/document.xml')).toBe(new AdmZip(foreign).readAsText('word/document.xml'));
  });
});

// The save adds a paragraph after a table that ends the body when a page count needs one. The block list has to have it from the start.
describe('a section break that an insert makes', () => {
  it('is listed once when the last section holds no blocks', async () => {
    const parser = new DocxParser(SECTION_SHAPES['trailing-empty-section'].build());
    const ast = await parser.getAST();
    const end = ast.sections[0]!.nodes.slice(-1)[0]!;
    const out = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'insert', type: 'paragraph', anchor: end.id, position: 'after', text: 'New' } as Operation] });
    expect(out.success).toBe(true);
    const listed = ast.sections.flatMap((s) => s.nodes);
    expect(new Set(listed.map((n) => n.xml)).size).toBe(listed.length);
    const fresh = await new DocxParser(parser.rezip()).getAST();
    // The break paragraph is the last block of the first section, under the same id after reopening.
    expect(fresh.sections[0]!.nodes.slice(-1)[0]!.id).toBe(ast.sections[0]!.nodes.slice(-1)[0]!.id);
  });
});

describe('the closing paragraph after a final table', () => {
  const blocks = async (parser: DocxParser): Promise<number> => (await parser.getAST()).sections.flatMap((s) => s.nodes).length;

  it('is in the block list as soon as it exists', async () => {
    const parser = DocxParser.createNewDocument('report');
    const ast = await parser.getAST();
    const engine = new OperationEngine(ast, parser);
    expect((await engine.executeBatch({ operations: [table] })).success).toBe(true);
    const live = ast.sections.flatMap((s) => s.nodes);
    expect(live.length).toBe(await blocks(new DocxParser(parser.rezip(ast))));
    expect(live[live.length - 1].type).toBe('paragraph');
  });

  it('a failed batch keeps the table id and the versions, and an old expectedVersion stays refused', async () => {
    const doc = await Document.create({ template: 'report' });
    const paragraphs = (await cellsOf(doc)).filter((c) => /^[0-9A-F]{8}$/.test(c[0])).map((c) => c[0]);
    const [edited, other] = paragraphs.slice(-2);
    await doc.batch([table]);
    await doc.batch([{ action: 'replace', target: edited, text: 'Edited once.' } as Operation]);
    const ids = async () => (await cellsOf(doc)).map((c) => `${c[0]}@${c[1]}`);
    const before = await ids();
    await expect(doc.batch([
      { action: 'replace', target: edited, text: 'Two.' } as Operation,
      { action: 'list', operation: 'continue', target: other, listType: 'bullet' } as Operation,
    ])).rejects.toThrow();
    expect(await ids()).toEqual(before);
    await expect(doc.batch([{ action: 'replace', target: edited, text: 'Overwritten.', expectedVersion: 1 } as Operation])).rejects.toThrow(/version/i);
  });
});

describe('a new drawing id', () => {
  it('is not one that another drawing has as its edit id', () => {
    const xml = (other: string) =>
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"><w:body><wp:inline/>${other}</w:body></w:document>`;
    const firstId = (other: string): string => {
      const dom = new DOMParser().parseFromString(xml(other), 'text/xml');
      stampWordIds(dom as never);
      return (dom.getElementsByTagName('wp:inline')[0] as unknown as Element).getAttribute('wp14:anchorId')!;
    };
    const taken = firstId('');
    expect(firstId(`<wp:inline wp14:anchorId="11111111" wp14:editId="${taken}"/>`)).not.toBe(taken);
  });
});
