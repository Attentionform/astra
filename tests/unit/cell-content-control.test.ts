/**
 * A table cell may hold its paragraphs inside a block content control (`w:sdt`) or custom XML (`w:customXml`), as Word forms do. Such a
 * paragraph is text of the cell: search finds it, its hit names the cell address, and an edit through that address reaches it. It used to be
 * invisible, because only the paragraphs directly in the cell were read.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, composeDocument, searchDocument } from '../../packages/engine/src/internal';

async function withCell(cellBody: string, moreRows = '') {
  const parser = DocxParser.createNewDocument('blank');
  await composeDocument(parser, 'Intro.\n');
  const zip = new AdmZip(parser.rezip());
  const table = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${cellBody}</w:tc></w:tr>${moreRows}</w:tbl>`;
  zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace(/<w:sectPr\b/, `${table}<w:p/><w:sectPr`)));
  const reopened = new DocxParser(zip.toBuffer());
  return { parser: reopened, ast: await reopened.getAST() };
}

const control = (text: string) => `<w:sdt><w:sdtPr><w:alias w:val="Name"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:sdtContent></w:sdt>`;

describe('paragraphs of a cell inside a content control', () => {
  it('search finds the text and the cell address edits it', async () => {
    const { parser, ast } = await withCell(control('Ada Park'));
    const found = await searchDocument(parser, ast, 'Ada Park');
    expect(found.total).toBe(1);
    const cell = found.matches[0]!.cell!;
    expect(cell).toMatch(/^t_[0-9A-F]{8}:r1c1$/);
    const engine = new OperationEngine(ast, parser);
    const edit = await engine.executeBatch({ operations: [{ action: 'replace', target: cell, find: 'Ada', text: 'Grace' }] });
    expect(edit.success, JSON.stringify(edit.errors)).toBe(true);
    expect(parser.readDocumentXml()).toContain('Grace Park');
    // The control is kept around the edited paragraph.
    expect(parser.readDocumentXml()).toMatch(/<w:sdtContent><w:p\b[^]*Grace Park[^]*<\/w:sdtContent>/);
  });

  it('updateCell writes into the paragraph inside the control, and adds no second paragraph', async () => {
    const { parser, ast } = await withCell(control('Ada Park'));
    const cell = (await searchDocument(parser, ast, 'Ada Park')).matches[0]!.cell!;
    const engine = new OperationEngine(ast, parser);
    const edit = await engine.executeBatch({ operations: [{ action: 'table', operation: 'updateCell', target: cell.split(':')[0], rowIndex: 1, colIndex: 1, text: 'Grace Hopper' }] as never });
    expect(edit.success, JSON.stringify(edit.errors)).toBe(true);
    const xml = parser.readDocumentXml();
    expect(xml).not.toContain('Ada Park');
    expect(xml).toMatch(/<w:sdtContent><w:p\b[^]*Grace Hopper[^]*<\/w:sdtContent>/);
    expect(xml.match(/Grace Hopper/g)).toHaveLength(1);
  });

  it.each([
    ['setCellAlignment', { operation: 'setCellAlignment', rowIndex: 1, colIndex: 1, align: 'right' }, /<w:sdtContent><w:p\b[^>]*><w:pPr>[^]*?<w:jc w:val="right"\/>/],
    ['setCellTextColor', { operation: 'setCellTextColor', rowIndex: 1, colIndex: 1, color: 'FF0000' }, /<w:sdtContent><w:p\b[^]*?<w:color w:val="FF0000"\/>[^]*?Ada Park/],
    ['setKeepTogether', { operation: 'setKeepTogether', keepTogether: true }, /<w:sdtContent><w:p\b[^>]*><w:pPr>[^]*?<w:keepNext\/>/],
  ])('%s reaches the paragraph inside the control and adds none', async (_name, params, expected) => {
    // keepTogether keeps each row but the last with the next, so the table has a second row.
    const { parser, ast } = await withCell(control('Ada Park'), '<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Next</w:t></w:r></w:p></w:tc></w:tr>');
    const table = (await searchDocument(parser, ast, 'Ada Park')).matches[0]!.cell!.split(':')[0];
    const engine = new OperationEngine(ast, parser);
    const edit = await engine.executeBatch({ operations: [{ action: 'table', target: table, ...params }] as never });
    expect(edit.success, JSON.stringify(edit.errors)).toBe(true);
    const xml = parser.readDocumentXml();
    expect(xml).toMatch(expected);
    const cell = xml.match(/<w:tc>[^]*?<\/w:tc>/)![0];
    expect(cell.match(/<w:p\b/g)).toHaveLength(1);
  });

  it('setCellTextColor colours the runs inside an inline control, smart tag and simple field of the cell', async () => {
    const inline = '<w:p><w:r><w:t xml:space="preserve">Name: </w:t></w:r><w:sdt><w:sdtPr><w:alias w:val="Name"/></w:sdtPr><w:sdtContent><w:r><w:t>Ada</w:t></w:r></w:sdtContent></w:sdt>'
      + '<w:smartTag w:uri="urn:x" w:element="place"><w:r><w:t xml:space="preserve"> Oslo</w:t></w:r></w:smartTag>'
      + '<w:fldSimple w:instr=" PAGE "><w:r><w:t xml:space="preserve"> 1</w:t></w:r></w:fldSimple></w:p>';
    const { parser, ast } = await withCell(inline);
    const table = (await searchDocument(parser, ast, 'Oslo')).matches[0]!.cell!.split(':')[0];
    const edit = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'table', target: table, operation: 'setCellTextColor', rowIndex: 1, colIndex: 1, color: 'FF0000' }] as never });
    expect(edit.success, JSON.stringify(edit.errors)).toBe(true);
    const cell = parser.readDocumentXml().match(/<w:tc>[^]*?<\/w:tc>/)![0];
    for (const word of ['Name: ', 'Ada', ' Oslo', ' 1']) {
      const run = cell.match(new RegExp(`<w:r>(?:(?!</w:r>).)*>${word}</w:t></w:r>`))![0];
      expect(run, word).toContain('<w:color w:val="FF0000"/>');
    }
  });

  it.each([
    ['locked against editing', '<w:lock w:val="contentLocked"/>'],
    ['bound to custom XML', '<w:dataBinding w:xpath="/root/name" w:storeItemID="{11111111-2222-3333-4444-555555555555}"/>'],
  ])('a control %s is not edited, and the refusal says why', async (_label, property) => {
    const { parser, ast } = await withCell(`<w:sdt><w:sdtPr>${property}</w:sdtPr><w:sdtContent><w:p><w:r><w:t>Ada Park</w:t></w:r></w:p></w:sdtContent></w:sdt>`);
    const cell = (await searchDocument(parser, ast, 'Ada Park')).matches[0]!.cell!;
    const engine = new OperationEngine(ast, parser);
    const edit = await engine.executeBatch({ operations: [{ action: 'replace', target: cell, find: 'Ada', text: 'Grace' }] });
    expect(edit.success).toBe(false);
    expect(JSON.stringify(edit.errors)).toMatch(/content control/);
    expect(parser.readDocumentXml()).toContain('Ada Park');
    const update = await engine.executeBatch({ operations: [{ action: 'table', operation: 'updateCell', target: cell.split(':')[0], rowIndex: 1, colIndex: 1, text: 'Grace' }] as never });
    expect(update.success).toBe(false);
    expect(parser.readDocumentXml()).toContain('Ada Park');
  });

  it('numbers the paragraphs of the cell in reading order, direct, in a control and in custom XML', async () => {
    const { parser, ast } = await withCell(
      `<w:p><w:r><w:t>First</w:t></w:r></w:p>${control('Second')}<w:customXml w:element="note"><w:p><w:r><w:t>Third</w:t></w:r></w:p></w:customXml>`,
    );
    const cellOf = async (q: string) => (await searchDocument(parser, ast, q)).matches[0]?.cell;
    expect(await cellOf('First')).toMatch(/:r1c1:p1$/);
    expect(await cellOf('Second')).toMatch(/:r1c1:p2$/);
    expect(await cellOf('Third')).toMatch(/:r1c1:p3$/);
    const engine = new OperationEngine(ast, parser);
    const edit = await engine.executeBatch({ operations: [{ action: 'replace', target: (await cellOf('Third'))!, text: 'Changed' }] });
    expect(edit.success, JSON.stringify(edit.errors)).toBe(true);
    expect(parser.readDocumentXml()).toMatch(/<w:customXml w:element="note"><w:p\b[^]*Changed/);
  });
});
