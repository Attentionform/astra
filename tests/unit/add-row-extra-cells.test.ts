import { describe, it, expect } from 'vitest';
import { Document } from '../../packages/engine/src/index';

describe('addRow with more cells than the row holds', () => {
  const table = async () => Document.create({ markdown: '| a | b |\n| - | - |\n| 1 | 2 |\n' });
  it('refuses and changes nothing, and takes exactly as many or fewer', async () => {
    const doc = await table();
    const ast = (doc as unknown as { ast: { sections: Array<{ nodes: Array<{ id: string; type: string }> }> } }).ast;
    const target = ast.sections[0]!.nodes.find((n) => n.type === 'table')!.id;
    expect(target).toBeTruthy();
    const before = await doc.inspect();
    await expect(doc.batch([{ action: 'table', operation: 'addRow', target, cells: ['3', '4', '5'] }] as never)).rejects.toThrow(/3 cells.*has 2/);
    expect(await doc.inspect()).toBe(before);
    await doc.batch([{ action: 'table', operation: 'addRow', target, cells: ['3'] }] as never);
    expect(await doc.inspect()).toContain('3');
  });
});
