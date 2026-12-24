/** A document for someone else carries nothing that is not on its pages, and the result says what it still holds. */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser } from '../../packages/engine/src/parser';
import { sanitizeDocxBuffer } from '../../packages/engine/src/sanitizer';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const relation = (id: string, type: string, target: string, mode = '') => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"${mode}/>`;

const make = (change: (zip: AdmZip, edit: (name: string, find: string, text: string) => void) => void): Buffer => {
  const zip = new AdmZip(DocxParser.createNewDocument('blank').rezip());
  change(zip, (name, find, text) => zip.updateFile(name, Buffer.from(zip.readAsText(name).replace(find, text))));
  return zip.toBuffer();
};
const rels = 'word/_rels/document.xml.rels';
const everything = (buf: Buffer): string => new AdmZip(buf).getEntries().map((e) => `${e.entryName}\n${e.getData().toString('latin1')}`).join('\n');
const body = (xml: string) => (zip: AdmZip, edit: (n: string, f: string, t: string) => void) => edit('word/document.xml', '<w:body>', `<w:body>${xml}`);

describe('data beside the pages', () => {
  it('removes stored data that nothing shows, printer settings, mail merge, comments in the XML and paths of pictures', () => {
    const input = make((zip, edit) => {
      zip.addFile('customXml/item1.xml', Buffer.from('<r><a>MARK-stored</a></r>'));
      zip.addFile('customXml/itemProps1.xml', Buffer.from('<ds:datastoreItem ds:itemID="{11111111-1111-1111-1111-111111111111}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>'));
      zip.addFile('customXml/_rels/item1.xml.rels', Buffer.from(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relation('rId1', 'customXmlProps', 'itemProps1.xml')}</Relationships>`));
      zip.addFile('word/printerSettings/printerSettings1.bin', Buffer.from('MARK-printer'));
      edit(rels, '</Relationships>', `${relation('rC', 'customXml', '../customXml/item1.xml')}${relation('rP', 'printerSettings', 'printerSettings/printerSettings1.bin')}</Relationships>`);
      edit('[Content_Types].xml', '</Types>', '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.printerSettings"/></Types>');
      zip.updateFile('word/settings.xml', Buffer.from(`<w:settings xmlns:w="${W}"><w:mailMerge><w:mainDocumentType w:val="formLetters"/><w:dataType w:val="database"/><w:connectString w:val="Password=MARK-password"/></w:mailMerge></w:settings>`));
      body(`<!-- MARK-comment --><w:p><w:r><w:t>shown</w:t></w:r></w:p><w:sectPr><w:printerSettings xmlns:r="${R}" r:id="rP"/></w:sectPr>`)(zip, edit);
    });
    const out = sanitizeDocxBuffer(input).buffer;
    const all = everything(out);
    expect(all).not.toMatch(/MARK-|customXml\/item1|printerSettings1|w:printerSettings|relationships\/printerSettings|mailMerge/);
    expect(all).toContain('shown');
  });

  it('keeps stored data that a control shows, and the sources of a bibliography', () => {
    const store = '{22222222-2222-2222-2222-222222222222}';
    const input = make((zip, edit) => {
      zip.addFile('customXml/item1.xml', Buffer.from('<r><a>BOUND-value</a></r>'));
      zip.addFile('customXml/itemProps1.xml', Buffer.from(`<ds:datastoreItem ds:itemID="${store}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>`));
      zip.addFile('customXml/_rels/item1.xml.rels', Buffer.from(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relation('rId1', 'customXmlProps', 'itemProps1.xml')}</Relationships>`));
      zip.addFile('customXml/item2.xml', Buffer.from('<b:Sources xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography"><b:Source>SOURCE-book</b:Source></b:Sources>'));
      edit(rels, '</Relationships>', `${relation('rC', 'customXml', '../customXml/item1.xml')}${relation('rD', 'customXml', '../customXml/item2.xml')}</Relationships>`);
      body(`<w:sdt><w:sdtPr><w:dataBinding w:xpath="/r/a" w:storeItemID="${store}"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>BOUND-value</w:t></w:r></w:p></w:sdtContent></w:sdt>`)(zip, edit);
    });
    const all = everything(sanitizeDocxBuffer(input).buffer);
    expect(all).toContain('customXml/item1.xml');
    expect(all).toContain('SOURCE-book');
  });

  it('empties a picture name or description that is a path, and keeps other descriptions', () => {
    const drawing = (name: string, descr: string) => `<wp:docPr id="1" name="${name}" descr="${descr}"/>`;
    const input = make((zip, edit) => body(`<w:p><w:r><w:t>x</w:t></w:r></w:p>`)(zip, edit));
    const zip = new AdmZip(input);
    zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace('<w:body>', `<w:body><w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1" cy="1"/>${drawing('C:\\Users\\ann\\a.png', '/home/ann/a.png')}<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="urn:x"/></a:graphic></wp:inline></w:drawing></w:r></w:p><w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1" cy="1"/>${drawing('Picture 2', 'Sales by region, up/down')}<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="urn:x"/></a:graphic></wp:inline></w:drawing></w:r></w:p>`)));
    const all = everything(sanitizeDocxBuffer(zip.toBuffer()).buffer);
    expect(all).not.toContain('ann');
    expect(all).toContain('Sales by region, up/down');
  });

  it('strips picture data by what the file is, not by its name', () => {
    const exif = Buffer.concat([Buffer.from('ffd8ffe1', 'hex'), Buffer.from([0, 18]), Buffer.from('Exif\0\0MARK-place'), Buffer.from('ffda0002ffd9', 'hex')]);
    const gif = Buffer.concat([Buffer.from('GIF89a'), Buffer.from([1, 0, 1, 0, 0, 0, 0]), Buffer.from([0x21, 0xfe, 11]), Buffer.from('MARK-author'), Buffer.from([0, 0x2c, 0, 0, 0, 0, 1, 0, 1, 0, 0, 2, 2, 0x44, 1, 0, 0x3b])]);
    const input = make((zip) => {
      zip.addFile('word/media/image1.png', exif);
      zip.addFile('word/media/image2.gif', gif);
      zip.updateFile('[Content_Types].xml', Buffer.from(zip.readAsText('[Content_Types].xml').replace('</Types>', '<Default Extension="png" ContentType="image/png"/><Default Extension="gif" ContentType="image/gif"/></Types>')));
    });
    expect(everything(sanitizeDocxBuffer(input).buffer)).not.toContain('MARK-');
  });

  it('says what it still holds', () => {
    const input = make((zip, edit) => {
      zip.addFile('word/embeddings/Microsoft_Excel_Worksheet.xlsx', new AdmZip().toBuffer());
      body('<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>h</w:t></w:r><w:fldSimple w:instr=" AUTHOR "><w:r><w:t>Ann</w:t></w:r></w:fldSimple></w:p>')(zip, edit);
    });
    const report = sanitizeDocxBuffer(input, { hiddenText: 'keep' }).report;
    expect(report.kept.hiddenText).toBe(1);
    for (const part of [/AUTHOR/, /embedded/i]) expect(report.stillHolds.join('; ')).toMatch(part);
    expect(sanitizeDocxBuffer(make(() => {})).report.stillHolds).toEqual([]);
  });
});
