/** A table or a picture goes into a header or footer (C8). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { inEveryLayer } from '../helpers/layers';

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const table = (more: object = {}): object => ({ action: 'insert', type: 'table', target: 'header', rows: [['Northwind', 'Report']], ...more });
const picture = (more: object = {}): object => ({ action: 'image', operation: 'insert', target: 'header', fileData: PNG, width: 914400, height: 457200, altText: 'Logo', ...more });
async function made(operations: object[]): Promise<{ doc: Document; zip: AdmZip; body: string; part: (name: string) => string }> {
  const doc = await Document.create();
  await doc.batch(operations as never);
  const zip = new AdmZip(await doc.toBuffer());
  const part = (name: string): string => zip.getEntry(name)?.getData().toString('utf8') ?? '';
  return { doc, zip, body: part('word/document.xml'), part };
}
const headers = (zip: AdmZip): string[] => zip.getEntries().map((e) => e.entryName).filter((n) => /^word\/header\d*\.xml$/.test(n));

describe('drawing in a header or footer', () => {
  it('puts a table there and ends the part with a paragraph', async () => {
    const { doc, zip, body, part } = await made([table({ width: 'page' })]);
    const xml = part(headers(zip)[0]);
    expect(xml).toContain('<w:tbl>');
    expect(xml).toMatch(/<\/w:tbl><w:p\b[^>]*\/?>(<\/w:p>)?<\/w:hdr>/);
    expect(xml).toContain('w:tblInd w:w="-1440"');
    expect(body).not.toContain('<w:tbl>');
    expect(body).toContain('w:headerReference');
    expect((await doc.validate()).valid).toBe(true);
  });

  it('puts a picture there, with the picture related to that part', async () => {
    const { doc, zip, body, part } = await made([picture({ x: 'right', y: 'top', relativeTo: 'page' })]);
    const name = headers(zip)[0];
    const xml = part(name);
    const id = /r:embed="(\w+)"/.exec(xml)![1];
    const rels = part(name.replace('word/', 'word/_rels/') + '.rels');
    const target = new RegExp(`Id="${id}"[^>]*Target="(media/[^"]+)"`).exec(rels)![1];
    expect(zip.getEntry(`word/${target}`)).toBeTruthy();
    expect(part('word/_rels/document.xml.rels')).not.toContain(target);
    expect(xml).toContain('<wp:align>right</wp:align>');
    expect(body).not.toContain('<w:drawing>');
    expect((await doc.validate()).valid).toBe(true);
    // The part and its picture are still there after the file is opened and saved again.
    const again = new AdmZip(await (await Document.open(await doc.toBuffer())).toBuffer());
    expect(again.getEntry(`word/${target}`)).toBeTruthy();
    expect(again.getEntry(name)!.getData().toString('utf8')).toContain(`r:embed="${id}"`);
  });

  it('takes first-page and footer parts, insert type image, and keeps picture ids apart', async () => {
    const { doc, zip, part } = await made([
      { action: 'image', operation: 'insert', anchor: 'end', fileData: PNG, width: 914400, height: 914400 },
      picture({ pageType: 'first' }),
      { action: 'insert', type: 'image', target: 'footer', fileData: PNG, width: 914400, height: 914400 },
      table({ target: 'footer' }),
      { action: 'image', operation: 'insert', anchor: 'end', fileData: PNG, width: 914400, height: 914400 },
    ]);
    const parts = zip.getEntries().map((e) => e.entryName).filter((n) => /^word\/(document|header\d*|footer\d*)\.xml$/.test(n));
    const ids = parts.flatMap((n) => [...part(n).matchAll(/<wp:docPr id="(\d+)"/g)].map((m) => m[1]));
    expect(ids).toHaveLength(4);
    expect(new Set(ids).size).toBe(4);
    expect(part('word/document.xml')).toContain('<w:titlePg');
    expect((await doc.validate()).valid).toBe(true);
  });

  it('adds after what a header already has', async () => {
    const { zip, part } = await made([{ action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Kept' }, table(), picture()]);
    expect(headers(zip)).toHaveLength(1);
    const xml = part(headers(zip)[0]);
    expect(xml.indexOf('Kept')).toBeLessThan(xml.indexOf('<w:tbl>'));
    expect(xml.indexOf('<w:tbl>')).toBeLessThan(xml.indexOf('<w:drawing>'));
  });

  it('stays valid when the header is rewritten or removed afterwards', async () => {
    const rewritten = await made([picture(), { action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Plain' }]);
    expect((await rewritten.doc.validate()).valid).toBe(true);
    const removed = await made([picture(), { action: 'headerFooter', operation: 'remove', targetType: 'header' }]);
    expect((await removed.doc.validate()).valid).toBe(true);
    // A new header must not take up the relationships of the one that was removed.
    await removed.doc.batch([{ action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Again' }] as never);
    expect((await removed.doc.validate()).valid).toBe(true);
    expect(removed.zip.getEntries().length).toBeGreaterThan(0);
  });

  it('changes a table that is in a header, by the address that the insert gives', async () => {
    const doc = await Document.create();
    const said = await doc.batch([table({ pageType: 'first', width: 'page' })] as never);
    expect(JSON.stringify(said)).toContain('header.first:table:1');
    const changed = await doc.batch([
      { action: 'table', target: 'header.first:table:1', operation: 'setCellShading', rowIndex: 1, colIndex: 1, fill: 'primary' },
      { action: 'table', target: 'header.first:table:1', operation: 'updateCell', rowIndex: 1, colIndex: 2, text: 'Filed' },
      { action: 'style', target: 'header.first:table:1:r1c1', color: 'white', indentLeft: 'margin' },
    ] as never);
    expect(JSON.stringify(changed)).not.toContain('t_part');
    const zip = new AdmZip(await doc.toBuffer());
    const xml = zip.getEntry(headers(zip)[0])!.getData().toString('utf8');
    expect(xml).toContain('w:fill="1E3A8A"');
    expect(xml).toContain('Filed');
    expect(xml).toContain('<w:color w:val="FFFFFF"/>');
    expect(xml).toContain('w:left="1332"');
    expect(xml).not.toContain('data-astra-id');
    expect((await doc.validate()).valid).toBe(true);
    await expect(doc.batch([{ action: 'table', target: 'header:table:1', operation: 'setRowHeights', heightTwips: 800 }] as never)).rejects.toThrow(/header:table:1/);
  });

  it('says that an anchor is not used, and refuses a section that is not there', async () => {
    const doc = await Document.create();
    expect(JSON.stringify(await doc.batch([picture({ anchor: 'end' })] as never))).toMatch(/anchor is not used for the header/);
    await expect(made([picture({ sectionIndex: 4 })])).rejects.toThrow(/E_VALIDATION/);
  });

  it('is the same through every layer', async () => {
    const out = await inEveryLayer([table({ width: 'page' }), picture({ pageType: 'first' })]);
    expect(out.cli).toContain('w:headerReference');
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
  });
});
