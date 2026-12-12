/** The footers of report and proposal count pages to a bookmark at the end of the body: a save keeps it there, or makes it again (W11). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser } from '../../packages/engine/src/parser';
import { OperationEngine } from '../../packages/engine/src/operation-engine';

async function report() {
  const parser = DocxParser.createNewDocument('report');
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const apply = async (...operations: object[]) => expect((await engine.executeBatch({ operations } as never)).errors).toEqual([]);
  return { parser, ast, apply };
}

/** The blocks of the body in the saved file, and the index of the one that holds the end bookmark. */
function bookmarkAt(parser: DocxParser) {
  const xml = new AdmZip(parser.rezip()).readAsText('word/document.xml');
  const whole = /<w:body>(.*)<\/w:body>/s.exec(xml)![1];
  // Without the properties of the last section, which close the body.
  const body = whole.slice(0, whole.lastIndexOf('<w:sectPr'));
  const rest = body.slice(body.indexOf('w:name="_AstraEnd"'));
  const atEnd = body.includes('w:name="_AstraEnd"') && rest.endsWith('</w:p>') && rest.split('</w:p>').length === 2 && !rest.includes('<w:tbl>');
  return { xml, count: xml.split('w:name="_AstraEnd"').length - 1, atEnd };
}

describe('the end bookmark', () => {
  it('is made again after the paragraph that holds it was deleted', async () => {
    const { parser, ast, apply } = await report();
    const nodes = ast.sections[ast.sections.length - 1].nodes;
    await apply({ action: 'delete', target: nodes[nodes.length - 1].id });
    const found = bookmarkAt(parser);
    expect(found.count).toBe(1);
    expect(found.atEnd).toBe(true);
  });

  it('goes after a table that was added at the end', async () => {
    const { parser, apply } = await report();
    await apply({ action: 'insert', type: 'table', anchor: 'end', rows: [['a']] });
    const found = bookmarkAt(parser);
    expect(found.count).toBe(1);
    expect(found.atEnd).toBe(true);
    expect(found.xml).toMatch(/<\/w:tbl><w:p\b[^>]*>(?:(?!<\/w:p>).)*_AstraEnd/s);
    expect((await parser.validateOOXML({})).errors).toEqual([]);
  });

  it('saves the same twice', async () => {
    const { parser, apply } = await report();
    await apply({ action: 'insert', type: 'table', anchor: 'end', rows: [['a']] });
    expect(bookmarkAt(parser).xml).toBe(bookmarkAt(parser).xml);
  });

  it('is not added to a document whose footers do not count with it', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const engine = new OperationEngine(await parser.getAST(), parser);
    await engine.executeBatch({ operations: [{ action: 'insert', type: 'table', anchor: 'end', position: 'after', rows: [['a']] }] } as never);
    expect(bookmarkAt(parser).count).toBe(0);
  });
});
