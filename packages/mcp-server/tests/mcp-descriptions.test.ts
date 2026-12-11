import { describe, it, expect } from 'vitest';
import { LEAN6_DESCRIPTIONS } from '../../engine/src/tool-layer/lib/mcp/descriptions';
import { describeOperation } from '../../engine/src/operation-reference';

// The long rules of each action are not in the execute_batch description (every conversation would carry them): describe_operation answers them for
// the action that a model is about to use. The description must point to it, and the answer must hold the rules.
const answer = (action: string): string => JSON.stringify(describeOperation(action));

describe('mcp execute_batch discoverability', () => {
  it('points to describe_operation and keeps the unit rules that every action shares', () => {
    const desc = LEAN6_DESCRIPTIONS.execute_batch;
    expect(desc).toContain('describe_operation');
    expect(desc).toContain('ECMA-376');
    expect(desc.length).toBeLessThan(2_600);
  });

  it('documents section, page-setup, headerFooter, and image EMU operations in describe_operation', () => {
    expect(answer('section')).toContain('setColumns');
    expect(answer('pageSetup')).toContain('sectionIndex');
    expect(answer('pageSetup')).toContain('25mm');
    expect(answer('headerFooter')).toContain('{PAGE}');
    expect(answer('image')).toContain('EMU');
    expect(answer('callout')).toContain('indigo');
    expect(answer('trackedChange')).toContain('revisionResolution');
    expect(answer('comment')).toContain('comment:3');
  });
});
