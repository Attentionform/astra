/**
 * Every numeric field of every operation says what the number means: its unit, or what it counts.
 */
import { describe, it, expect } from 'vitest';
import { operationActions, operationJsonSchema } from '../src/operation-fields';

interface Node { $ref?: string; type?: string; description?: string; anyOf?: Node[]; allOf?: Node[]; oneOf?: Node[]; items?: Node; properties?: Record<string, Node>; definitions?: Record<string, Node> }

function undescribed(action: string): string[] {
  const schema = operationJsonSchema(action) as Node;
  const found: string[] = [];
  const walk = (node: Node, path: string, description: string, depth: number): void => {
    if (depth > 8) return;
    const said = node.description ?? description;
    if (node.$ref) return walk(schema.definitions![node.$ref.split('/').pop()!], path, said, depth + 1);
    if ((node.type === 'number' || node.type === 'integer') && said === '') found.push(`${action}.${path}`);
    for (const choice of [...(node.anyOf ?? []), ...(node.allOf ?? []), ...(node.oneOf ?? [])]) walk(choice, path, said, depth + 1);
    if (node.items) walk(node.items, `${path}[]`, said, depth + 1);
    for (const [key, value] of Object.entries(node.properties ?? {})) walk(value, path ? `${path}.${key}` : key, '', depth + 1);
  };
  walk(schema, '', '', 0);
  return found;
}

describe('numeric operation fields', () => {
  it.each(operationActions())('%s: each has a description', (action) => {
    expect(undescribed(action)).toEqual([]);
  });
});
