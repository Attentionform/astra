/**
 * How long a document takes when it is built from operations (D3): a new process each time, with contents, sections and tables, as a
 * built-in recipe will have. The numbers are printed, so that the CI log holds them; the limit only catches a jump.
 */
import { describe, it, expect } from 'vitest';
import { execFileSync } from 'child_process';
import * as path from 'path';

const SCRIPT = `
const { DocxParser, OperationEngine } = require(process.argv[1]);
const operations = [{ action: 'insert', type: 'paragraph', anchor: 'end', text: 'Report', id: 'title' }];
for (let s = 0; s < 6; s++) {
  operations.push({ action: 'insert', type: 'paragraph', anchor: 'end', text: 'Heading ' + s, id: 'h' + s }, { action: 'namedStyle', operation: 'apply', styleName: 'Heading1', target: 'h' + s });
  for (let p = 0; p < 5; p++) operations.push({ action: 'insert', type: 'paragraph', anchor: 'end', text: 'A sentence of body text that says something about the work. '.repeat(3), id: 'p' + s + '_' + p });
  operations.push({ action: 'insert', type: 'table', anchor: 'end', headers: ['Item', 'Quarter', 'Amount'], rows: [['a', 'Q1', '1'], ['b', 'Q2', '2'], ['c', 'Q3', '3']] });
}
operations.push({ action: 'field', operation: 'insertTOC', anchor: 'title', position: 'after', title: 'Contents' });
operations.push({ action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Report' }, { action: 'field', operation: 'insertPageNumber', target: 'footer' });
const build = () => {
  const parser = DocxParser.createNewDocument('blank');
  const result = new OperationEngine(parser.readAST(), parser).executeBatchSync({ operations: structuredClone(operations) });
  if (!result.success) throw new Error(JSON.stringify(result.errors));
  return parser.rezip();
};
const times = [];
for (let i = 0; i < 3; i++) { const from = process.hrtime.bigint(); build(); times.push(Number(process.hrtime.bigint() - from) / 1e6); }
process.stdout.write(JSON.stringify({ first: Math.round(times[0]), again: Math.round(times[2]), operations: operations.length }));
`;

describe('creation time', () => {
  it('a document with contents, sections and tables is built synchronously, in a new process', () => {
    const engine = path.resolve(__dirname, '../../packages/engine/dist/internal.js');
    const measured = JSON.parse(execFileSync(process.execPath, ['-e', SCRIPT, engine], { encoding: 'utf8' })) as { first: number; again: number; operations: number };
    process.stdout.write(`creation of ${measured.operations} operations: first ${measured.first} ms, repeated ${measured.again} ms\n`);
    expect(measured.first).toBeLessThan(10_000);
  }, 60_000);
});
