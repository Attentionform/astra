/** `insert` type `table`: the cells of every row match the grid, and nothing is invented (the report's finding from the Python SDK scenario). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';

async function tableXml(doc: Document): Promise<string> {
  const xml = new AdmZip(Buffer.from(await doc.toBuffer())).readAsText('word/document.xml');
  return xml.slice(xml.indexOf('<w:tbl>'), xml.indexOf('</w:tbl>') + 8);
}
const rowsOf = (tbl: string): string[][] =>
  [...tbl.matchAll(/<w:tr[ >][\s\S]*?<\/w:tr>/g)].map((tr) => [...tr[0].matchAll(/<w:tc>[\s\S]*?<\/w:tc>/g)].map((tc) => [...tc[0].matchAll(/<w:t[ >][^<]*|<w:t>[^<]*/g)].map((t) => t[0].replace(/^<w:t[^>]*>/, '')).join('')));

describe('insert table shape', () => {
  it('rows without headers make a table with no header row and no invented text', async () => {
    const doc = await Document.create({ markdown: '# T\n' });
    await doc.table([['a1', 'b1', 'c1'], ['a2', 'b2', 'c2']]);
    const tbl = await tableXml(doc);
    expect(rowsOf(tbl)).toEqual([['a1', 'b1', 'c1'], ['a2', 'b2', 'c2']]);
    expect(tbl).not.toContain('w:tblHeader');
    expect(tbl).not.toContain('Column 1');
    expect((tbl.match(/<w:gridCol /g) ?? []).length).toBe(3);
  });

  it('headers with rows keep the header row and its repeat marker', async () => {
    const doc = await Document.create({ markdown: '# T\n' });
    await doc.table([['1', '2', '3']], { headers: ['x', 'y', 'z'] });
    const tbl = await tableXml(doc);
    expect(rowsOf(tbl)).toEqual([['x', 'y', 'z'], ['1', '2', '3']]);
    expect(tbl).toContain('w:tblHeader');
  });

  it('headers alone make a header row only', async () => {
    const doc = await Document.create({ markdown: '# T\n' });
    await doc.batch([{ action: 'insert', type: 'table', anchor: 'end', position: 'after', headers: ['x', 'y'] } as never]);
    expect(rowsOf(await tableXml(doc))).toEqual([['x', 'y']]);
  });

  it('neither headers nor rows make the small starter table', async () => {
    const doc = await Document.create({ markdown: '# T\n' });
    await doc.batch([{ action: 'insert', type: 'table', anchor: 'end', position: 'after' } as never]);
    expect(rowsOf(await tableXml(doc))).toEqual([['Column 1', 'Column 2'], ['Data 1', 'Data 2']]);
  });

  it('refuses headers and rows of different widths, and a row of a different width, and changes nothing', async () => {
    const doc = await Document.create({ markdown: '# T\n' });
    const before = await doc.inspect({ fidelity: 'compact' });
    for (const bad of [
      { headers: ['x', 'y'], rows: [['1', '2', '3']] },
      { rows: [['1', '2', '3'], ['4', '5']] },
      { headers: ['x', 'y'], rows: [['1', '2'], ['3']] },
      { rows: [[]] },
    ]) {
      await expect(doc.batch([{ action: 'insert', type: 'table', anchor: 'end', position: 'after', ...bad } as never])).rejects.toMatchObject({ name: 'BatchError', code: 'E_VALIDATION' });
    }
    expect(await doc.inspect({ fidelity: 'compact' })).toBe(before);
  });
});
