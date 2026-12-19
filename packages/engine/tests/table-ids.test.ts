/** A table is named `t_` plus the paragraph id of its first cell, so that its id does not move when other tables do. */
import AdmZip from 'adm-zip';
import { describe, expect, it } from 'vitest';
import { Document } from '../src/index';
import { runDocumentTool } from '../src/tool-layer/document-tools';

const markdown = '# Plan\n\n| Site | Result |\n|---|---|\n| North | Steady |\n\nEnd.\n';

const nodes = (doc: Document) => doc.ast.sections.flatMap((section) => section.nodes);
const tables = (doc: Document) => nodes(doc).filter((n) => n.type === 'table').map((n) => n.id);
const reopen = async (doc: Document) => Document.open(await doc.toBuffer());
const firstCellParaId = async (doc: Document, which = 0): Promise<string> => {
  const xml = new AdmZip(await doc.toBuffer()).readAsText('word/document.xml');
  return /<w:p [^>]*w14:paraId="([0-9A-F]{8})"/.exec(xml.split('<w:tbl>')[which + 1]!)![1]!;
};

async function opened() {
  const doc = await reopen(await Document.create({ markdown }));
  return { doc, table: tables(doc)[0]!, title: nodes(doc)[0]!.id };
}

describe('table ids', () => {
  it('are t_ and the paragraph id of the first cell', async () => {
    const { doc, table } = await opened();
    expect(table).toBe(`t_${await firstCellParaId(doc)}`);
  });

  it('stay when a table is added above, live and after reopening', async () => {
    const { doc, table, title } = await opened();
    await doc.batch([{ action: 'insert', type: 'table', anchor: title, position: 'after', headers: ['New'], rows: [['x']] }] as never);
    expect(tables(doc)[1]).toBe(table);
    const again = await reopen(doc);
    expect(tables(again)[1]).toBe(table);
    await again.batch([{ action: 'table', operation: 'updateCell', target: table, row: 1, col: 1, text: 'Calm' }] as never);
    expect((await again.toMarkdown())).toContain('Calm');
  });

  it('stay when the text of the first cell is edited', async () => {
    const { doc, table } = await opened();
    await doc.batch([{ action: 'table', operation: 'updateCell', target: table, row: 1, col: 1, text: 'Place' }] as never);
    expect(tables(doc)).toEqual([table]);
    expect(tables(await reopen(doc))).toEqual([table]);
  });

  it.each([
    ['the first row is deleted', { action: 'table', operation: 'deleteRow', row: 1 }],
    ['the first column is deleted', { action: 'table', operation: 'deleteColumn', col: 1 }],
  ])('change when %s, and the result says from what to what', async (_name, operation) => {
    const { doc, table } = await opened();
    const result = await doc.batch([{ ...operation, target: table }] as never);
    const now = tables(doc)[0]!;
    expect(now).not.toBe(table);
    expect(result.renamedIds).toEqual({ [table]: now });
    expect(tables(await reopen(doc))).toEqual([now]);
  });

  it('keep the old name until the batch ends, so that a later operation of it still finds the table', async () => {
    const { doc, table } = await opened();
    await doc.batch([
      { action: 'table', operation: 'deleteRow', target: table, row: 1 },
      { action: 'table', operation: 'updateCell', target: table, row: 1, col: 1, text: 'South' },
    ] as never);
    expect(await doc.toMarkdown()).toContain('South');
  });
});

describe('table ids in the results', () => {
  it('a tool batch does not report a renamed table as new, and says what it was renamed to', async () => {
    const { doc, table } = await opened();
    const edited = await runDocumentTool(doc, 'execute_batch', { operations: [{ action: 'table', operation: 'deleteRow', target: table, row: 1 }] });
    expect(edited['createdNodeIds']).toEqual([]);
    expect(Object.keys(edited['renamedIds'] as object)).toEqual([table]);
    expect(tables(await reopen(doc))).toEqual(Object.values(edited['renamedIds'] as object));
  });

  it('compose says which id a new table has in the saved file', async () => {
    const { doc } = await opened();
    const composed = await runDocumentTool(doc, 'compose_document', { markdown: '| New |\n|---|\n| x |\n' });
    const persistent = composed['persistentIds'] as Record<string, string>;
    const made = (composed['createdNodeIds'] as string[]).find((id) => persistent[id]?.startsWith('t_'))!;
    expect(tables(await reopen(doc))).toContain(persistent[made]);
  });
});
