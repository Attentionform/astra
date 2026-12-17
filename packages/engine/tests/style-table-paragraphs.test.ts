/**
 * `style` on a whole table: paragraph and run keys reach every paragraph of every cell, and nothing is written on the table itself.
 */
import { describe, it, expect } from 'vitest';
import { validateBuffer } from '@attentionform/ooxml-validator';
import { DocxParser } from '../src/parser';
import { OperationEngine } from '../src/operation-engine';

const INNER = '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>inner</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';

async function run(operations: unknown[], parser = DocxParser.createNewDocument('blank')) {
  const engine = new OperationEngine(await parser.getAST(), parser);
  const result = await engine.executeBatch({ operations: operations as never });
  expect(result.success, JSON.stringify(result.errors)).toBe(true);
  return parser;
}

const outerTable = (parser: DocxParser): Element => parser.getDocumentDom().getElementsByTagName('w:tbl')[0] as unknown as Element;

/** The paragraphs that stand directly in the cells of the outer table, one entry per cell. */
function cellParagraphs(table: Element): Element[] {
  return Array.from(table.getElementsByTagName('w:p')).filter((p) => {
    let node = p.parentNode as Element;
    while (node.tagName !== 'w:tbl') node = node.parentNode as Element;
    return node === table;
  });
}

const attr = (el: Element, tag: string, name: string): string | null => el.getElementsByTagName(tag)[0]?.getAttribute(name) ?? null;

const table = (extra: Record<string, unknown> = {}) => ({ action: 'insert', type: 'table', anchor: 'default', position: 'after', rows: [['a', ''], ['', 'b']], id: 'x', ...extra });

async function expectValid(parser: DocxParser) {
  const report = await validateBuffer(parser.rezip());
  expect(report.errors).toEqual([]);
}

describe('style on a whole table', () => {
  it.each([['without columnAlign', {}], ['with columnAlign', { columnAlign: ['left', 'right'] }]])('gives every cell paragraph the spacing, %s', async (_name, extra) => {
    const parser = await run([table(extra), { action: 'style', target: 'x', spacingAfter: 0, indentFirstLine: 0 }]);
    const tbl = outerTable(parser);
    const paragraphs = cellParagraphs(tbl);
    expect(paragraphs).toHaveLength(4);
    for (const p of paragraphs) {
      expect(attr(p, 'w:spacing', 'w:after')).toBe('0');
      expect(attr(p, 'w:ind', 'w:firstLine')).toBe('0');
    }
    expect(Array.from(tbl.childNodes).map((n) => (n as Element).tagName)).not.toContain('w:pPr');
    await expectValid(parser);
  });

  it('works out a percent indent from the width of each cell', async () => {
    const parser = await run([table({ widths: [2000, 4000] }), { action: 'style', target: 'x', indentLeft: '10%' }]);
    const indents = cellParagraphs(outerTable(parser)).map((p) => Number(attr(p, 'w:ind', 'w:left')));
    expect(indents[0]).toBeGreaterThan(0);
    expect(indents[1]).toBeGreaterThan(indents[0]);
    expect(indents).toEqual([indents[0], indents[1], indents[0], indents[1]]);
  });

  it('leaves the paragraphs and the runs of a nested table as they were', async () => {
    const parser = await run([table()]);
    const dom = parser.getDocumentDom();
    const cell = dom.getElementsByTagName('w:tc')[0] as unknown as Element;
    const holder = new (await import('@xmldom/xmldom')).DOMParser().parseFromString(
      `<w:body xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${INNER}</w:body>`, 'text/xml'
    );
    const nested = dom.importNode(holder.getElementsByTagName('w:tbl')[0] as never, true) as unknown as Element;
    cell.insertBefore(nested as never, cell.getElementsByTagName('w:p')[0] as never);
    const saved = new DocxParser(parser.rezip());
    const id = (await saved.getAST()).sections.flatMap((s) => s.nodes).find((n) => n.type === 'table')!.id;
    await run([{ action: 'style', target: id, spacingAfter: 0, bold: true }], saved);
    const tables = saved.getDocumentDom().getElementsByTagName('w:tbl');
    const inner = tables[1] as unknown as Element;
    expect(inner.getElementsByTagName('w:spacing')).toHaveLength(0);
    expect(inner.getElementsByTagName('w:b')).toHaveLength(0);
    for (const p of cellParagraphs(tables[0] as unknown as Element)) expect(attr(p, 'w:spacing', 'w:after')).toBe('0');
    await expectValid(saved);
  });
});
