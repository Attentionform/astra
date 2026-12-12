/** What an agent reads about a tool is whole sentences: nothing that a slip in joining strings leaves behind. */
import { describe, it, expect } from 'vitest';
import { getToolDefinitions } from '../../packages/engine/src/tool-layer/lib/mcp/schema-dump';

describe('tool descriptions', () => {
  it('hold no NaN, undefined or object left over from building the text', () => {
    for (const tool of getToolDefinitions()) {
      expect(tool.description, tool.name).not.toMatch(/NaN|\[object |undefined(?=[A-Za-z'])/);
    }
  });

  it('say for new_document what a template brings', () => {
    const description = getToolDefinitions().find((t) => t.name === 'new_document')!.description;
    expect(description).toContain('A template brings styles, page setup, header, footer and placeholders');
  });
});
