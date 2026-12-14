/** Widths and indents that follow the page, a table indent, and a table from paper edge to paper edge (C14). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { inEveryLayer } from '../helpers/layers';

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
// A blank document is Letter (12240) with margins of 1440, so its text is 9360 wide.
const table = (more: object = {}): object => ({ action: 'insert', type: 'table', anchor: 'end', id: 't', rows: [['a', 'b']], ...more });
async function made(operations: object[]): Promise<{ doc: Document; xml: string }> {
  const doc = await Document.create();
  await doc.batch(operations as never);
  return { doc, xml: new AdmZip(await doc.toBuffer()).getEntry('word/document.xml')!.getData().toString('utf8') };
}
const grid = (xml: string): number[] => [...xml.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => Number(m[1]));
const indent = (xml: string): string | undefined => /<w:tblInd w:w="(-?\d+)" w:type="dxa"\/>/.exec(xml)?.[1];

describe('sizes that follow the page', () => {
  it('makes a new table as wide as asked', async () => {
    expect(grid((await made([table({ width: '50%' })])).xml)).toEqual([2340, 2340]);
    expect(grid((await made([table({ width: '2in' })])).xml)).toEqual([1440, 1440]);
    expect(grid((await made([table({ widths: ['25%', '75%'] })])).xml)).toEqual([2340, 7020]);
    expect(grid((await made([table({ width: '50%', widths: ['25%', '75%'] })])).xml)).toEqual([1170, 3510]);
    expect(indent((await made([table({ indent: '0.5in' })])).xml)).toBe('720');
  });

  it('takes a page width from one paper edge to the other', async () => {
    const { doc, xml } = await made([table({ width: 'page' })]);
    expect(grid(xml)).toEqual([6120, 6120]);
    expect(indent(xml)).toBe('-1440');
    expect((await doc.validate()).valid).toBe(true);
    const narrow = await made([{ action: 'pageSetup', margins: { left: 720, right: 720 } }, table({ width: 'page' })]);
    expect(indent(narrow.xml)).toBe('-720');
  });

  it('sets the width and the indent of a table that exists', async () => {
    const wide = await made([table(), { action: 'table', operation: 'setTableWidth', target: 't', width: 'page' }]);
    const said = await wide.doc.batch([{ action: 'table', operation: 'setTableWidth', target: 't', width: 'page' }] as never);
    expect(JSON.stringify(said)).not.toContain('layoutWarning');
    expect(grid(wide.xml)).toEqual([6120, 6120]);
    expect(indent(wide.xml)).toBe('-1440');
    const back = await made([table({ width: 'page' }), { action: 'table', operation: 'setTableWidth', target: 't', width: 'text' }]);
    expect(back.xml).toContain('<w:tblW w:w="5000" w:type="pct"/>');
    expect(indent(back.xml)).toBeUndefined();
    const moved = await made([table({ width: '50%' }), { action: 'table', operation: 'setTableAlignment', target: 't', indent: -360 }]);
    expect(indent(moved.xml)).toBe('-360');
  });

  it('indents a paragraph by a share of the text width or by the margin', async () => {
    const { xml } = await made([
      { action: 'insert', type: 'paragraph', anchor: 'end', id: 'p', text: 'x' },
      { action: 'style', target: 'p', indentLeft: '10%', indentRight: 'margin' },
    ]);
    expect(xml).toMatch(/<w:ind w:left="936" w:right="1440"\/>/);
    // In a page-wide band the cell's own margin of 108 is already there, so the text lines up with the body.
    const band = await made([table({ width: 'page', rows: [['a']] }), { action: 'style', target: 't:r1c1', indentLeft: 'margin', indentRight: '50%' }]);
    expect(band.xml).toMatch(/<w:ind w:left="1332" w:right="6012"\/>/);
  });

  it('sizes a picture from the page', async () => {
    const picture = (more: object): object => ({ action: 'image', operation: 'insert', anchor: 'end', fileData: PNG, ...more });
    expect((await made([picture({ width: 'page' })])).xml).toContain('<wp:extent cx="7772400" cy="7772400"/>');
    expect((await made([picture({ width: '50%', height: 914400 })])).xml).toContain('<wp:extent cx="2971800" cy="914400"/>');
  });

  it('refuses a size that cannot be', async () => {
    await expect(made([table({ width: 'wide' })])).rejects.toThrow(/E_VALIDATION/);
    await expect(made([table({ width: '50%', widths: [1000, 1000] })])).rejects.toThrow(/E_VALIDATION.*width/s);
    await expect(made([table({ width: 'page', indent: 0 })])).rejects.toThrow(/E_VALIDATION.*indent/s);
    await expect(made([table(), { action: 'table', operation: 'setTableAlignment', target: 't', align: 'center', indent: 100 }])).rejects.toThrow(/E_VALIDATION/);
  });

  it('is the same through every layer', async () => {
    const out = await inEveryLayer([table({ width: 'page', widths: ['30%', '70%'] }), { action: 'insert', type: 'paragraph', anchor: 'end', id: 'p', text: 'x' }, { action: 'style', target: 'p', indentLeft: 'margin' }]);
    expect(out.cli).toContain('w:tblInd');
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
  });
});
