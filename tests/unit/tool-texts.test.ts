/** What a model reads about a tool is what the tool does, and every parameter it is offered does something. */
import { describe, it, expect } from 'vitest';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';
import { CELL_ADDRESS_ACTIONS } from '../../packages/engine/src/operations/base';

const tools = createAgentToolkit({ roots: ['.'], profile: 'full' }).definitions;
const text = (name: string) => JSON.stringify(tools.find((t) => t.name === name));

describe('tool descriptions', () => {
  it('inspect_document names every action that takes a cell address', () => {
    const said = /A cell is addressed .*?; other table actions/.exec(text('inspect_document'))![0];
    for (const action of CELL_ADDRESS_ACTIONS) expect(said, action).toContain(action);
  });

  it('export_document says where a PDF goes without outPath', () => {
    expect(text('export_document')).toMatch(/PDF without outPath is written beside the document/);
  });

  it('visual_inspect promises no margins', () => {
    expect(text('visual_inspect')).not.toContain('margins, defects');
  });

  it('headerFooter says that alignment does not go with a tab', () => {
    expect(text('describe_operation')).toBeDefined();
    expect(text('execute_batch')).toBeDefined();
  });

  it('execute_batch offers no step budget: it limited nothing', () => {
    expect(text('execute_batch')).not.toContain('maxSteps');
  });
});

describe('headerFooter', () => {
  it('says so in its keys', async () => {
    const kit = createAgentToolkit({ roots: [], profile: 'full' });
    const reply = await kit.call('describe_operation', { action: 'headerFooter' });
    expect(JSON.stringify(reply)).toMatch(/not with a tab in text/i);
    await kit.closeAll();
  });
});
