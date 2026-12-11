import { describe, expect, it } from 'vitest';
import { getToolDefinitions, publishedToolSchema } from '../../packages/engine/src/tool-layer/lib/mcp/schema-dump';
import { ExecuteBatchSchema } from '../../packages/engine/src/tool-layer/lib/mcp/schemas';
import { operationActions } from '../../packages/engine/src/internal';

const published = () => getToolDefinitions().map((tool) => ({ name: tool.name, description: tool.description, parameters: publishedToolSchema(tool) }));

describe('MCP tool schema budget', () => {
  it('keeps the whole tool list that a client receives under 60,000 characters', () => {
    expect(JSON.stringify(published()).length).toBeLessThan(60_000);
  });

  it('every $ref in a published schema points at something that is there', () => {
    for (const tool of published()) {
      const root = tool.parameters;
      const walk = (value: unknown): void => {
        if (!value || typeof value !== 'object') return;
        const object = value as Record<string, unknown>;
        if (typeof object.$ref === 'string') {
          expect(object.$ref.startsWith('#/')).toBe(true);
          let target: unknown = root;
          for (const part of object.$ref.slice(2).split('/')) {
            target = (target as Record<string, unknown> | undefined)?.[part.replace(/~1/g, '/').replace(/~0/g, '~')];
          }
          expect(target, `${tool.name}: ${object.$ref}`).toBeDefined();
        }
        for (const child of Object.values(object)) walk(child);
      };
      walk(root);
    }
  });

  it('execute_batch is published in its short form and lists every action; describe_operation is the long form', () => {
    const batch = published().find((t) => t.name === 'execute_batch')!;
    const items = ((batch.parameters.properties as Record<string, { items: { properties: { action: { enum: string[] } }; description: string } }>).operations).items;
    expect(items.properties.action.enum).toEqual(operationActions());
    for (const action of operationActions()) expect(items.description, action).toContain(action);
    expect(items.description).toContain('describe_operation');
    expect(published().some((t) => t.name === 'describe_operation')).toBe(true);
  });

  it('a call is still checked against the complete schema: a field that no action has, or a missing required field, is refused', () => {
    const base = { sessionId: 's' };
    expect(ExecuteBatchSchema.safeParse({ ...base, operations: [{ action: 'replace', target: 'a', text: 'b' }] }).success).toBe(true);
    expect(ExecuteBatchSchema.safeParse({ ...base, operations: [{ action: 'replace', target: 'a', text: 'b', bogus: 1 }] }).success).toBe(false);
    expect(ExecuteBatchSchema.safeParse({ ...base, operations: [{ action: 'table', operation: 'nope', target: 't' }] }).success).toBe(false);
    expect(ExecuteBatchSchema.safeParse({ ...base, operations: [{ action: 'delete' }] }).success).toBe(false);
  });
});
