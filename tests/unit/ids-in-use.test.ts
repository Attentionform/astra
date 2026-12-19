// The ids an insert may not mint again: every body block and what the insert has added. The blocks are walked for the
// first questions and listed in a set after that, and both answer the same.
import { describe, expect, it } from 'vitest';
import { idsInUse } from '../../packages/engine/src/operations/insert';
import type { DocumentAST } from '@attentionform/astra-engine';

const ast = { sections: [{ nodes: [{ id: 'a' }, { id: 'b' }] }, { nodes: [{ id: 'c' }] }] } as unknown as DocumentAST;

describe('the ids in use', () => {
  it('are the body blocks and the added ids, however often they are asked for', () => {
    const ids = idsInUse(ast);
    ids.add('new');
    for (let round = 0; round < 4; round++) {
      expect(['a', 'b', 'c', 'new', 'x', 'y'].filter((id) => ids.has(id))).toEqual(['a', 'b', 'c', 'new']);
    }
    ids.add('later');
    expect(ids.has('later')).toBe(true);
  });
});
