/**
 * A tracked table edit replaces only the rows it changes. A row that carries a property change left pending by an earlier
 * edit (here a tracked column width) is not touched by a later edit of another row, so it must stay as it is: not deleted
 * and inserted again. Found when a tracked addColumn scaled every cell width and a later tracked merge replaced every row.
 */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, validateDocxBuffer } from '@attentionform/astra-engine';
import { makeDocx } from '../helpers/make-docx';
import { shapes, tableXml } from '../helpers/table-shapes';

async function step(buffer: Buffer, op: Record<string, unknown>) {
  const parser = new DocxParser(buffer);
  const ast = await parser.getAST();
  const node = ast.sections[0].nodes.find((n) => n.type === 'table')!;
  const result = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'table', target: node.id, ...op }] as never });
  expect(result.success, JSON.stringify(result.errors)).toBe(true);
  return parser.rezip();
}
const rows = (b: Buffer) => [...new AdmZip(b).readAsText('word/document.xml').matchAll(/<w:tr[ >][\s\S]*?<\/w:tr>/g)].map((m) => m[0]);

describe('pending property changes survive a later tracked edit of another row', () => {
  it('a pending width change in every cell, then a tracked merge in the last row: only that row is replaced', async () => {
    let doc = makeDocx({ body: tableXml(shapes.plain), settings: '<w:trackRevisions/>' });
    doc = await step(doc, { operation: 'setColumnWidth', index: 1, width: 1500 });
    const before = rows(doc);
    expect(before.every((r) => r.includes('<w:tcPrChange'))).toBe(true);
    doc = await step(doc, { operation: 'mergeCells', fromRow: before.length, fromCol: 1, toRow: before.length, toCol: 2 });
    const after = rows(doc);
    // The merged row is replaced (a deleted copy and an inserted row); every other row is the same row, still carrying its change.
    expect(after.length).toBe(before.length + 1);
    for (const row of after.slice(0, before.length - 1)) {
      expect(row).not.toMatch(/<w:trPr>[\s\S]*?<w:(ins|del) /);
      expect(row).toContain('<w:tcPrChange');
    }
    expect((await validateDocxBuffer(doc)).ok).toBe(true);
  });
});
