/** More than one paragraph, and a table, inside a cell (C7). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { inEveryLayer } from '../helpers/layers';
import { resolveTableSelector } from '../../packages/engine/src/table-selector';

const body = async (doc: Document): Promise<string> => new AdmZip(await doc.toBuffer()).getEntry('word/document.xml')!.getData().toString('utf8');
/** The text of each paragraph of the first cell, with `[table]` for a table in it. */
const firstCell = (xml: string): string[] => {
  const start = xml.indexOf('<w:tc>');
  let depth = 0;
  let end = start;
  for (const tag of xml.slice(start).matchAll(/<(\/?)w:tc>/g)) {
    depth += tag[1] ? -1 : 1;
    if (depth === 0) { end = start + tag.index!; break; }
  }
  const cell = xml.slice(start, end).replace(/<w:tbl>.*?<\/w:tbl>/g, '<w:p><w:t>[table]</w:t></w:p>');
  return [...cell.matchAll(/<w:p(?: [^>]*)?\/>|<w:p[ >].*?<\/w:p>/g)].map((m) => [...m[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((t) => t[1]).join(''));
};
const table = (rows: unknown): object => ({ action: 'insert', type: 'table', anchor: 'end', rows, id: 'tbl' });
const into = (anchor: string, text: string, more: object = {}): object => ({ action: 'insert', type: 'paragraph', anchor, text, ...more });
const made = async (operations: object[]): Promise<{ xml: string; warnings: string[] }> => {
  const doc = await Document.create();
  const result = await doc.batch(operations as never);
  return { xml: await body(doc), warnings: result.warnings ?? [] };
};
const refused = async (operations: object[]): Promise<string> => (await Document.create()).batch(operations as never).then(() => '', (e: Error) => e.message);

describe('content inside a cell', () => {
  it('takes several paragraphs for a cell of a new table', async () => {
    const { xml } = await made([table([[['From', 'Acme Ltd', '**1 Main Street**'], 'x']])]);
    expect(firstCell(xml)).toEqual(['From', 'Acme Ltd', '1 Main Street']);
    expect(xml).toContain('<w:b/>');
  });

  it('inserts paragraphs at the end, the start and next to a paragraph of a cell, and says their addresses', async () => {
    const { xml, warnings } = await made([
      table([['middle', 'x']]),
      into('tbl:r1c1', 'last'),
      into('tbl:r1c1', 'first', { position: 'before' }),
      into('tbl:r1c1:p2', 'after middle', { position: 'after' }),
    ]);
    expect(firstCell(xml)).toEqual(['first', 'middle', 'after middle', 'last']);
    expect(warnings.join(' ')).toContain('tbl:r1c1:p2');
    expect(xml).not.toContain('data-astra-id');
  });

  it('puts a table inside a cell, as wide as the cell, and keeps a paragraph after it', async () => {
    const { xml } = await made([table([['outer', 'x']]), { action: 'insert', type: 'table', anchor: 'tbl:r1c1', rows: [['a', 'b']] }]);
    expect(firstCell(xml)).toEqual(['outer', '[table]', '']);
    const widths = [...xml.matchAll(/<w:tblW w:w="(\d+)"/g)].map((m) => Number(m[1]));
    expect(widths[1]).toBeLessThanOrEqual(widths[0] / 2);
  });

  it('records the insert when changes are tracked', async () => {
    const doc = await Document.create();
    await doc.batch([table([['one', 'x']])] as never);
    const result = await doc.batch([into('tbl:r1c1', 'two', { trackChanges: true })] as never);
    expect(result.revisionIds?.length).toBeGreaterThan(0);
    expect(await body(doc)).toContain('<w:ins ');
  });

  it('refuses what a cell cannot take, with what to do', async () => {
    const t = table([['one', 'x']]);
    expect(await refused([t, { action: 'insert', type: 'pageBreak', anchor: 'tbl:r1c1' }])).toMatch(/E_VALIDATION.*a paragraph, a table or a picture/);
    expect(await refused([t, into('tbl:r1c1', 'two', { id: 'mine' })])).toMatch(/E_VALIDATION.*address/);
    expect(await refused([t, into('tbl:r2c1', 'two')])).toMatch(/E_VALIDATION.*row 2/);
  });

  it('is the same through every layer', async () => {
    const out = await inEveryLayer([table([[['From', 'Acme'], 'x']]), into('tbl:r1c1', 'Street 1')]);
    expect(out.cli).toContain('Street 1');
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
  });
});

it('says how to name a table that the same batch makes', () => {
  expect(() => resolveTableSelector({ sections: [] } as never, 'table:1:r1c1')).toThrow(/made in the same batch.*<id>:r1c1/);
});
