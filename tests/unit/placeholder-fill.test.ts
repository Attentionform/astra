/**
 * Filling a placeholder gives ordinary text. The new text does not keep the `Placeholder` (template) or `PlaceholderText` (Word) character
 * style, and a content control whose placeholder was replaced no longer says that it shows one (`w:showingPlcHdr`), as when a person types
 * into it in Word. A plain text control can be filled through its paragraph; a drop-down, date, checkbox, bound or locked control stays closed.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, composeDocument, listPlaceholders } from '../../packages/engine/src/internal';

async function docWith(bodyXml: string) {
  const parser = DocxParser.createNewDocument('blank');
  await composeDocument(parser, 'Intro.\n');
  const zip = new AdmZip(parser.rezip());
  zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace(/<w:sectPr\b/, `${bodyXml}<w:sectPr`)));
  const reopened = new DocxParser(zip.toBuffer());
  const ast = await reopened.getAST();
  return { parser: reopened, ast, engine: new OperationEngine(ast, reopened) };
}
const inline = (props: string, text: string) =>
  `<w:sdt><w:sdtPr>${props}<w:showingPlcHdr/></w:sdtPr><w:sdtContent><w:r><w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr><w:t>${text}</w:t></w:r></w:sdtContent></w:sdt>`;
const idOf = async (parser: DocxParser, ast: Awaited<ReturnType<DocxParser['getAST']>>, text: string) =>
  listPlaceholders(parser, ast).find((p) => p.text === text)!.target!;

describe('filling a placeholder', () => {
  it('a template placeholder filled with find loses the Placeholder style and leaves the list', async () => {
    const parser = DocxParser.createNewDocument('report');
    const result = await composeDocument(parser, '# Q3 Review\n\nRevenue grew.\n');
    const date = result.placeholdersRemaining!.find((p) => p.text === '[Date]')!;
    const engine = new OperationEngine(await parser.getAST(), parser);
    expect((await engine.executeBatch({ operations: [{ action: 'replace', target: date.target!, find: '[Date]', text: '11 December 2026' }] })).success).toBe(true);
    const xml = parser.readDocumentXml();
    const run = /<w:r>(?:(?!<\/w:r>).)*11 December 2026(?:(?!<\/w:r>).)*<\/w:r>/s.exec(xml)![0];
    expect(run).not.toContain('Placeholder');
    expect(listPlaceholders(parser, await parser.getAST()).map((p) => p.text)).not.toContain('11 December 2026');
  });

  it('a placeholder paragraph replaced whole loses the style too', async () => {
    const parser = DocxParser.createNewDocument('report');
    const result = await composeDocument(parser, '# Q3 Review\n\nRevenue grew.\n');
    const client = result.placeholdersRemaining!.find((p) => p.text === '[Client or audience]')!;
    const engine = new OperationEngine(await parser.getAST(), parser);
    expect((await engine.executeBatch({ operations: [{ action: 'replace', target: client.target!, text: 'Board of directors' }] })).success).toBe(true);
    expect(listPlaceholders(parser, await parser.getAST()).map((p) => p.text)).not.toContain('Board of directors');
  });

  it('an inline text control is filled through its paragraph and no longer shows a placeholder', async () => {
    const { parser, ast, engine } = await docWith(`<w:p><w:r><w:t xml:space="preserve">Name: </w:t></w:r>${inline('<w:text/>', 'Click or tap here to enter text.')}</w:p>`);
    const target = await idOf(parser, ast, 'Click or tap here to enter text.');
    const edit = await engine.executeBatch({ operations: [{ action: 'replace', target, find: 'Click or tap here to enter text.', text: 'Ada Park' }] });
    expect(edit.success, JSON.stringify(edit.errors)).toBe(true);
    const xml = parser.readDocumentXml();
    expect(xml).toMatch(/<w:sdtContent><w:r>(?:(?!<\/w:r>).)*Ada Park/s);
    expect(xml).not.toContain('showingPlcHdr');
    expect(xml).not.toContain('PlaceholderText');
    expect(listPlaceholders(parser, await parser.getAST())).toEqual([]);
  });

  it('a block control in a table cell no longer shows a placeholder once its paragraph is filled', async () => {
    const block = `<w:sdt><w:sdtPr><w:showingPlcHdr/></w:sdtPr><w:sdtContent><w:p><w:r><w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr><w:t>Enter a name.</w:t></w:r></w:p></w:sdtContent></w:sdt>`;
    const { parser, ast, engine } = await docWith(`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${block}</w:tc></w:tr></w:tbl><w:p/>`);
    const target = await idOf(parser, ast, 'Enter a name.');
    expect((await engine.executeBatch({ operations: [{ action: 'replace', target, find: 'Enter a name.', text: 'Ada Park' }] })).success).toBe(true);
    const xml = parser.readDocumentXml();
    expect(xml).not.toContain('showingPlcHdr');
    expect(xml).not.toContain('PlaceholderText');
  });

  it.each([
    ['a drop-down', '<w:dropDownList><w:listItem w:displayText="Yes" w:value="Yes"/></w:dropDownList>'],
    ['a date', '<w:date><w:dateFormat w:val="d MMMM yyyy"/></w:date>'],
    ['a bound', '<w:dataBinding w:xpath="/root/name" w:storeItemID="{00000000-0000-0000-0000-000000000000}"/>'],
    ['a locked', '<w:lock w:val="contentLocked"/>'],
  ])('%s control is not edited from outside', async (_kind, props) => {
    const { parser, ast, engine } = await docWith(`<w:p><w:r><w:t xml:space="preserve">Pick: </w:t></w:r>${inline(props, 'Choose an item.')}</w:p>`);
    const target = await idOf(parser, ast, 'Choose an item.');
    const edit = await engine.executeBatch({ operations: [{ action: 'replace', target, find: 'Choose an item.', text: 'Yes' }] });
    expect(edit.success).toBe(false);
    expect(parser.readDocumentXml()).toContain('Choose an item.');
  });
});
