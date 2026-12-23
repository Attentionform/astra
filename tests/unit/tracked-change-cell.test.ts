/** `trackedChange` accept and reject take a cell address, the id that search and inspect give for text in a table. */
import { describe, it, expect } from 'vitest';
import { Document } from '../../packages/engine/src/index';

async function changedTable(): Promise<{ doc: Document; left: string; right: string }> {
  const doc = await Document.create({ markdown: '| a | b |\n|---|---|\n| one | two |\n' });
  const left = (await doc.search('one')).matches[0].cell!;
  const right = (await doc.search('two')).matches[0].cell!;
  await doc.replace(left, 'uno', { trackChanges: true });
  await doc.replace(right, 'dos', { trackChanges: true });
  return { doc, left, right };
}

describe('accept and reject by cell address', () => {
  it('resolves the changes of that cell only', async () => {
    const { doc, left } = await changedTable();
    await doc.batch([{ action: 'trackedChange', operation: 'accept', target: left }]);
    expect((await doc.search('one', { includeDeleted: true })).total).toBe(0);
    expect((await doc.search('two', { includeDeleted: true })).total).toBe(1);
    await doc.close();
  });

  it('rejects the changes of that cell only', async () => {
    const { doc, right } = await changedTable();
    await doc.batch([{ action: 'trackedChange', operation: 'reject', target: right }]);
    expect((await doc.search('dos')).total).toBe(0);
    expect((await doc.search('uno')).total).toBe(1);
    await doc.close();
  });

  it('names what works when the address has no cell', async () => {
    const { doc, left } = await changedTable();
    const missing = left.replace(/r\d+c\d+$/, 'r9c9');
    await expect(doc.batch([{ action: 'trackedChange', operation: 'accept', target: missing }])).rejects.toThrow(/r9c9|row/i);
    await doc.close();
  });
});
