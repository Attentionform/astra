/**
 * A table cell may hold its paragraphs inside a block content control (`w:sdt`) or custom XML (`w:customXml`), as Word forms do. Such a
 * paragraph is text of the cell: search finds it, its hit names the cell address, and an edit through that address reaches it. It used to be
 * invisible, because only the paragraphs directly in the cell were read.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, composeDocument, searchDocument } from '../../packages/engine/src/internal';

async function withCell(cellBody: string) {
  const parser = DocxParser.createNewDocument('blank');
  await composeDocument(parser, 'Intro.\n');
  const zip = new AdmZip(parser.rezip());
  const table = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${cellBody}</w:tc></w:tr></w:tbl>`;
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
    const cell = found.hits[0]!.cell!;
    expect(cell).toMatch(/^t_\d+:r1c1$/);
    const engine = new OperationEngine(ast, parser);
    const edit = await engine.executeBatch({ operations: [{ action: 'replace', target: cell, find: 'Ada', text: 'Grace' }] });
    expect(edit.success, JSON.stringify(edit.errors)).toBe(true);
    expect(parser.readDocumentXml()).toContain('Grace Park');
    // The control is kept around the edited paragraph.
    expect(parser.readDocumentXml()).toMatch(/<w:sdtContent><w:p\b[^]*Grace Park[^]*<\/w:sdtContent>/);
  });

  it('updateCell writes into the paragraph inside the control, and adds no second paragraph', async () => {
    const { parser, ast } = await withCell(control('Ada Park'));
    const cell = (await searchDocument(parser, ast, 'Ada Park')).hits[0]!.cell!;
    const engine = new OperationEngine(ast, parser);
    const edit = await engine.executeBatch({ operations: [{ action: 'table', operation: 'updateCell', target: cell.split(':')[0], rowIndex: 1, colIndex: 1, text: 'Grace Hopper' }] as never });
    expect(edit.success, JSON.stringify(edit.errors)).toBe(true);
    const xml = parser.readDocumentXml();
    expect(xml).not.toContain('Ada Park');
    expect(xml).toMatch(/<w:sdtContent><w:p\b[^]*Grace Hopper[^]*<\/w:sdtContent>/);
    expect(xml.match(/Grace Hopper/g)).toHaveLength(1);
  });

  it.each([
    ['locked against editing', '<w:lock w:val="contentLocked"/>'],
    ['bound to custom XML', '<w:dataBinding w:xpath="/root/name" w:storeItemID="{11111111-2222-3333-4444-555555555555}"/>'],
  ])('a control %s is not edited, and the refusal says why', async (_label, property) => {
    const { parser, ast } = await withCell(`<w:sdt><w:sdtPr>${property}</w:sdtPr><w:sdtContent><w:p><w:r><w:t>Ada Park</w:t></w:r></w:p></w:sdtContent></w:sdt>`);
    const cell = (await searchDocument(parser, ast, 'Ada Park')).hits[0]!.cell!;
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
    const cellOf = async (q: string) => (await searchDocument(parser, ast, q)).hits[0]?.cell;
    expect(await cellOf('First')).toMatch(/:r1c1:p1$/);
    expect(await cellOf('Second')).toMatch(/:r1c1:p2$/);
    expect(await cellOf('Third')).toMatch(/:r1c1:p3$/);
    const engine = new OperationEngine(ast, parser);
    const edit = await engine.executeBatch({ operations: [{ action: 'replace', target: (await cellOf('Third'))!, text: 'Changed' }] });
    expect(edit.success, JSON.stringify(edit.errors)).toBe(true);
    expect(parser.readDocumentXml()).toMatch(/<w:customXml w:element="note"><w:p\b[^]*Changed/);
  });
});
