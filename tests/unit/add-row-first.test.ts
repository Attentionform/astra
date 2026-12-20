import { describe, it, expect } from 'vitest';
import { Document } from '../../packages/engine/src/index';

describe('addRow with afterIndex 0', () => {
  it('puts the row above the first, and the table can still be edited by the same id', async () => {
    const doc = await Document.create({ markdown: '| name | n |\n| - | - |\n| one | 1 |\n' });
    const ast = (doc as unknown as { ast: { sections: Array<{ nodes: Array<{ id: string; type: string }> }> } }).ast;
    const target = ast.sections[0]!.nodes.find((n) => n.type === 'table')!.id;
    await doc.batch([
      { action: 'table', operation: 'addRow', target, afterIndex: 0, cells: ['TOP', 'x'] },
      { action: 'table', operation: 'addRow', target, afterIndex: 0, cells: ['TOPMOST', 'y'] },
    ] as never);
    const text = await doc.inspect();
    expect(text.indexOf('TOPMOST')).toBeGreaterThan(-1);
    expect(text.indexOf('TOPMOST')).toBeLessThan(text.indexOf('TOP |') > -1 ? text.indexOf('TOP |') : text.lastIndexOf('TOP'));
    expect(text.lastIndexOf('TOP')).toBeLessThan(text.indexOf('name'));
    expect(text.indexOf('name')).toBeLessThan(text.indexOf('one'));
  });
});
