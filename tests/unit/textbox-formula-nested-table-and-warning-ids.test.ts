import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { Document, DocxParser, convertAstToHtml, createBlankDocxBuffer } from '../../packages/engine/src/index';
import { collectUnits } from '../../packages/engine/src/search';

const NS = [
  'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"',
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'xmlns:v="urn:schemas-microsoft-com:vml"',
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
];

function make(body: string): Buffer {
  const zip = new AdmZip(createBlankDocxBuffer('blank'));
  const xml = zip.readAsText('word/document.xml');
  const at = xml.indexOf('<w:body>') + '<w:body>'.length;
  const add = NS.filter((ns) => !xml.includes(ns.split('=')[0]!)).join(' ');
  const written = (xml.slice(0, at) + body + xml.slice(xml.lastIndexOf('<w:sectPr'))).replace('<w:document ', `<w:document ${add} `);
  zip.updateFile('word/document.xml', Buffer.from(written, 'utf8'));
  return zip.toBuffer();
}

describe('a formula in a text box that has two copies', () => {
  const box = '<w:txbxContent><w:p><w:r><w:t xml:space="preserve">eq </w:t></w:r><m:oMath><m:r><m:t>E=mc</m:t></m:r></m:oMath></w:p></w:txbxContent>';
  const paragraph =
    '<w:p><w:r><w:t>Before box.</w:t></w:r><w:r><mc:AlternateContent><mc:Choice Requires="wps">' +
    `<w:drawing><wps:wsp><wps:txbx>${box}</wps:txbx></wps:wsp></w:drawing></mc:Choice>` +
    `<mc:Fallback><w:pict><v:shape><v:textbox>${box}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>`;

  it('is found once by search', async () => {
    const parser = new DocxParser(make(paragraph));
    const units = collectUnits(parser, await parser.getAST(), { scope: 'all', includeDeleted: false });
    expect(units.filter((unit) => unit.text === 'E=mc')).toHaveLength(1);
  });

  it('is written once in HTML', async () => {
    const parser = new DocxParser(make(paragraph));
    const html = convertAstToHtml(await parser.getAST(), 'T', parser);
    expect(html.split('Equation: E=mc').length - 1).toBe(1);
  });
});

describe('the text of a cell', () => {
  const cell = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
  const table = (cells: string) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cells}</w:tr></w:tbl>`;
  const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const shown = async (body: string) => {
    const doc = await Document.open(make(body + p('end')));
    return doc.inspect();
  };

  it('shows a table inside it, with its words', async () => {
    const text = JSON.stringify(await shown(table(cell(table(cell(p('Nested one')) + cell(p('Nested two'))) + p('Outer')) + cell(p('Sibling')))));
    expect(text).toContain('[Table: Nested one / Nested two] Outer');
  });

  it('shows the words of a content control', async () => {
    const text = JSON.stringify(await shown(table(cell(`<w:sdt><w:sdtContent>${p('Controlled words')}</w:sdtContent></w:sdt>`) + cell(p('Sibling')))));
    expect(text).toContain('Controlled words');
  });
});

describe('a warning that names a new block', () => {
  it('names it by the id of the saved file', async () => {
    const doc = await Document.create({ markdown: 'Text.\n' });
    const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
    const result = await doc.batch([{ action: 'image', operation: 'insert', anchor: 'end', position: 'after', fileData: png, width: '10mm' }] as never);
    const warning = result.warnings.find((w) => w.includes('alt text'))!;
    const made = result.createdByOperation.flat()[0]!;
    expect(warning).toContain(`'${made}'`);
    expect(warning).not.toContain('img_');
  });
});
