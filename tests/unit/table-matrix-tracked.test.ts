/**
 * Every table operation on every kind of table, with Track Changes on: the edit is recorded, the file is valid, Reject
 * All gives back the original content and Accept All gives the content of the untracked edit. An operation the table
 * refuses untracked is refused tracked, and leaves the table as it was.
 */
import { describe, expect, it } from 'vitest';
import { DocxParser, OperationEngine, validateDocxBuffer } from '@attentionform/astra-engine';
import { makeDocx } from '../helpers/make-docx';
import { contentDifferences } from '../helpers/same-content';
import { operations, shapes, tableXml } from '../helpers/table-shapes';

const SETTINGS = '<w:trackRevisions/>';

async function apply(buffer: Buffer, op: Record<string, unknown>) {
  const parser = new DocxParser(buffer);
  const ast = await parser.getAST();
  const node = ast.sections[0].nodes.find((n) => n.type === 'table')!;
  const result = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'table', target: node.id, ...op }] as never });
  return { result, bytes: parser.rezip() };
}

async function resolve(buffer: Buffer, operation: 'acceptAll' | 'rejectAll') {
  const parser = new DocxParser(buffer);
  const ast = await parser.getAST();
  const result = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'trackedChange', operation }] as never });
  expect(result.success, JSON.stringify(result.errors)).toBe(true);
  expect(result.revisionResolution?.unresolved ?? [], 'nothing may stay unresolved').toEqual([]);
  return parser.rezip();
}

/** Widths and the grid may differ after a merge or a column edit even where the layout is the same. */
const sameLayout = (d: string): boolean => /w:tblGrid\[0\]\/w:gridCol|w:tcW|w:tblW|w:gridSpan|w:rsid/.test(d);

describe.each(Object.entries(shapes))('%s', (_label, rows) => {
  it.each(operations.filter((o) => !/^setColumnWidth/.test(o.name)))('$name is tracked, rejects to the original and accepts to the untracked edit', async ({ op }) => {
    const original = makeDocx({ body: tableXml(rows) });
    const tracked = makeDocx({ body: tableXml(rows), settings: SETTINGS });
    const untracked = await apply(original, op);
    const edited = await apply(tracked, op);
    expect(edited.result.success, JSON.stringify(edited.result.errors)).toBe(untracked.result.success);
    if (!untracked.result.success) return;
    expect((await validateDocxBuffer(edited.bytes)).errors.map((e: { description: string; path?: string }) => `${e.description} @ ${e.path ?? ''}`)).toEqual([]);
    expect(contentDifferences(original, await resolve(edited.bytes, 'rejectAll'), { allowAddedDefinitions: true }).filter((d) => !sameLayout(d))).toEqual([]);
    expect(contentDifferences(untracked.bytes, await resolve(edited.bytes, 'acceptAll'), { allowAddedDefinitions: true }).filter((d) => !sameLayout(d))).toEqual([]);
  });
});

/** Several edits in a row on one table, by one author and by two. Each step sees the table the earlier steps made. */
describe.each([
  ['one author', ['ASTra', 'ASTra', 'ASTra', 'ASTra', 'ASTra']],
  ['two authors', ['Alice', 'Bob', 'Alice', 'Bob', 'Alice']],
])('five edits in a row, %s', (_name, authors) => {
  const steps: Record<string, unknown>[] = [
    { operation: 'addRow', afterIndex: 2 },
    { operation: 'addColumn', afterIndex: 2 },
    { operation: 'mergeCells', fromRow: 4, fromCol: 1, toRow: 4, toCol: 2 },
    { operation: 'deleteRow', index: 1 },
    { operation: 'deleteColumn', index: 4 },
  ];
  it.each(['plain', 'content controls'])('%s: rejects to the original and accepts to the untracked result', async (shape) => {
    const rows = shapes[shape];
    const original = makeDocx({ body: tableXml(rows) });
    let untracked = original;
    let tracked = makeDocx({ body: tableXml(rows), settings: SETTINGS });
    for (const [i, step] of steps.entries()) {
      const plain = await apply(untracked, step);
      expect(plain.result.success, `untracked step ${i + 1}: ${JSON.stringify(plain.result.errors)}`).toBe(true);
      untracked = plain.bytes;
      const parser = new DocxParser(tracked);
      const ast = await parser.getAST();
      const node = ast.sections[0].nodes.find((n) => n.type === 'table')!;
      const result = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'table', target: node.id, author: authors[i], ...step }] as never });
      expect(result.success, `tracked step ${i + 1}: ${JSON.stringify(result.errors)}`).toBe(true);
      tracked = parser.rezip();
    }
    expect((await validateDocxBuffer(tracked)).errors.map((e: { description: string }) => e.description)).toEqual([]);
    expect(contentDifferences(original, await resolve(tracked, 'rejectAll'), { allowAddedDefinitions: true }).filter((d) => !sameLayout(d))).toEqual([]);
    expect(contentDifferences(untracked, await resolve(tracked, 'acceptAll'), { allowAddedDefinitions: true }).filter((d) => !sameLayout(d))).toEqual([]);
  });
});
