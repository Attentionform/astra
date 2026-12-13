/** The look of a table is given where the table is made: column alignment and no lines, besides style and widths (C12). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { inEveryLayer } from '../helpers/layers';

const table = (more: object): object => ({ action: 'insert', type: 'table', anchor: 'end', headers: ['Item', 'Price'], rows: [[['Paper', 'A4'], '4.00']], ...more });
const body = async (operation: object): Promise<string> => {
  const doc = await Document.create();
  await doc.batch([operation] as never);
  return new AdmZip(await doc.toBuffer()).getEntry('word/document.xml')!.getData().toString('utf8');
};
const alignments = (xml: string): string[] => [...xml.matchAll(/<w:tc>.*?<\/w:tc>/g)].map((c) => [...c[0].matchAll(/<w:jc w:val="(\w+)"/g)].map((m) => m[1]).join('+'));

describe('table look at insert', () => {
  it('aligns every paragraph of a column', async () => {
    const xml = await body(table({ columnAlign: ['left', 'right'] }));
    expect(alignments(xml)).toEqual(['left', 'right', 'left+left', 'right']);
  });

  it('draws no lines with borders none, over a table style too', async () => {
    for (const more of [{ borders: 'none' }, { borders: 'none', tableStyle: 'TableGrid' }]) {
      const edges = /<w:tblBorders>(.*?)<\/w:tblBorders>/.exec(await body(table(more)))![1];
      expect([...edges.matchAll(/w:val="(\w+)"/g)].map((m) => m[1])).toEqual(Array(6).fill('nil'));
    }
  });

  it('refuses a list of the wrong length or an unknown word', async () => {
    const refused = async (more: object): Promise<string> => body(table(more)).then(() => '', (e: Error) => e.message);
    expect(await refused({ columnAlign: ['left'] })).toMatch(/E_VALIDATION.*columnAlign.*2/);
    expect(await refused({ columnAlign: ['left', 'middle'] })).toMatch(/E_VALIDATION/);
    expect(await refused({ borders: 'some' })).toMatch(/E_VALIDATION/);
  });

  it('is the same through every layer', async () => {
    const out = await inEveryLayer([table({ columnAlign: ['left', 'right'], borders: 'none' })]);
    expect(out.cli).toContain('Price');
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
  });
});
