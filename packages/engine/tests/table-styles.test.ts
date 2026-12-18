import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../src/index';

const part = async (doc: Document, name: string): Promise<string> => new AdmZip(await doc.toBuffer()).readAsText(`word/${name}.xml`);
const style = (xml: string, id: string): string => new RegExp(`<w:style [^>]*w:styleId="${id}".*?</w:style>`).exec(xml)?.[0] ?? '';

describe('table styles', () => {
  it('Booktabs: three lines, on a new table and on one that is there', async () => {
    const doc = await Document.create();
    await doc.compose('| A | B |\n|---|---|\n| 1 | 2 |\n');
    await doc.batch([{ action: 'namedStyle', operation: 'apply', styleName: 'booktabs', target: 'table:1' } as never]);
    const body = await part(doc, 'document');
    expect(body).toContain('<w:tblStyle w:val="Booktabs"/>');
    expect(body).not.toMatch(/<w:tblBorders>|<w:shd |<w:color /);
    const booktabs = style(await part(doc, 'styles'), 'Booktabs');
    expect(booktabs).toMatch(/<w:tblBorders><w:top w:val="single" w:sz="12"[^>]*\/><w:bottom w:val="single" w:sz="12"/);
    expect(booktabs).toMatch(/<w:tblStylePr w:type="firstRow"><w:tcPr><w:tcBorders><w:bottom w:val="single" w:sz="6"/);
  });

  it('insert table takes the preset by name', async () => {
    const doc = await Document.create();
    await doc.compose('Before.');
    await doc.batch([{ action: 'insert', type: 'table', anchor: 'end', position: 'after', rows: [['a', 'b']], headers: ['x', 'y'], tableStyle: 'Booktabs' } as never]);
    expect(await part(doc, 'document')).toContain('<w:tblStyle w:val="Booktabs"/>');
    expect(style(await part(doc, 'styles'), 'Booktabs')).not.toBe('');
  });

  it('namedStyle creates and changes a table style', async () => {
    const doc = await Document.create();
    await doc.compose('| A |\n|---|\n| 1 |\n');
    await doc.batch([
      { action: 'namedStyle', operation: 'create', styleName: 'Results', kind: 'table', properties: { fontSize: 18, spacingAfter: 0 }, tableBorders: { insideH: { sz: 4, color: '808080' } }, headerRow: { bold: true, fill: 'EEEEEE' }, bandFill: 'F7F7F7' } as never,
      { action: 'namedStyle', operation: 'modify', styleName: 'Results', headerRow: { bold: false } } as never,
      { action: 'namedStyle', operation: 'apply', styleName: 'Results', target: 'table:1' } as never,
    ]);
    const made = style(await part(doc, 'styles'), 'Results');
    expect(made).toMatch(/w:type="table"/);
    expect(made).toContain('<w:insideH w:val="single" w:sz="4" w:space="0" w:color="808080"/>');
    expect(made).toContain('<w:b w:val="0"/>');
    expect(made).toContain('w:fill="EEEEEE"');
    expect(made).toMatch(/w:type="band1Horz".*w:fill="F7F7F7"/);
    expect(await part(doc, 'document')).toContain('<w:tblStyle w:val="Results"/>');
  });

  it('refuses table parts on a paragraph style and a paragraph style on a table', async () => {
    const doc = await Document.create();
    await doc.compose('| A |\n|---|\n| 1 |\n');
    await expect(doc.batch([{ action: 'namedStyle', operation: 'create', styleName: 'P', bandFill: 'F7F7F7' } as never])).rejects.toThrow(/describe a table style/);
    await expect(doc.batch([{ action: 'namedStyle', operation: 'apply', styleName: 'Normal', target: 'table:1' } as never])).rejects.toThrow(/not a table style/);
  });
});
