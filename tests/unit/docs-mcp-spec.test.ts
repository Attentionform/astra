import { describe, it, expect } from 'vitest';
import * as fs from 'fs';
import * as path from 'path';
import { TEMPLATE_NAMES, TOON_FLAG_LEGEND } from '@attentionform/astra-engine';
import { CELL_ADDRESS_ACTIONS } from '../../packages/engine/src/operations/base';
import { getToolDefinitions, publishedToolSchema, compactToolSchema } from '../../packages/engine/src/tool-layer/lib/mcp/schema-dump';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { toolTable } from '../../packages/engine/src/tool-layer/tool-table';

// docs/mcp-specification.md states what the MCP server takes. These checks compare its counts and lists with the schemas and the code.
const root = path.resolve(__dirname, '..', '..');
const read = (p: string): string => fs.readFileSync(path.join(root, p), 'utf8');
const doc = read('docs/mcp-specification.md');

interface Schema {
  properties?: Record<string, { enum?: string[]; items?: { enum?: string[] } }>;
  required?: string[];
}
const schemas = new Map<string, Schema>(
  fs
    .readdirSync(path.join(root, 'schemas/mcp'))
    .filter((f) => f.endsWith('.json') && !f.startsWith('_'))
    .map((f) => [f.slice(0, -'.json'.length), (JSON.parse(read(`schemas/mcp/${f}`)) as { parameters: Schema }).parameters])
);
const actions = schemas.get('describe_operation')!.properties!.action.enum!;

/** The text of the section of one tool, from its heading to the next heading. */
function section(tool: string): string {
  const start = doc.indexOf(`\n#### \`${tool}\`\n`);
  expect(start, `no section for ${tool}`).toBeGreaterThanOrEqual(0);
  const body = doc.indexOf('\n', start + 1);
  const end = doc.slice(body).search(/\n#{2,4} /);
  return doc.slice(start + 1, end < 0 ? undefined : body + end);
}

/** The rows of the "Input Parameters" table of a tool: name, then the cells of the row. */
function parameterRows(tool: string): Map<string, string[]> {
  const table = /\*\*Input Parameters:\*\*\n\|.*\n\|.*\n((?:\|.*\n)+)/.exec(section(tool));
  expect(table, `no parameter table for ${tool}`).not.toBeNull();
  const lines = table![1].trimEnd().split('\n');
  const rows = new Map(lines.map((line) => {
    const cells = line.split(/(?<!\\)\|/).slice(1, -1).map((c) => c.trim());
    return [cells[0].replace(/`/g, ''), cells] as const;
  }));
  expect(rows.size, `a parameter is listed twice for ${tool}`).toBe(lines.length);
  return rows;
}

/** The names written as `code` in a piece of text. */
const codeNames = (text: string): string[] => [...text.matchAll(/`([^`]+)`/g)].map((m) => m[1]);

/** A number written with thousands separators, as `41,000`. */
const stated = (pattern: RegExp): number => Number(pattern.exec(doc)![1].replace(/,/g, ''));

describe('docs/mcp-specification.md matches the MCP server', () => {
  it('states the number of tools and has a section for each', () => {
    const counts = [...doc.matchAll(/(\d+)[ -][Tt]ools?\b/g)].map((m) => Number(m[1]));
    expect(counts.length).toBeGreaterThan(0);
    expect(new Set(counts)).toEqual(new Set([schemas.size]));
    const sections = [...doc.matchAll(/^#### `([a-z_]+)`$/gm)].map((m) => m[1]);
    expect(sections.sort()).toEqual([...schemas.keys()].sort());
  });

  it.each([...schemas.keys()])('lists the parameters of %s, which are required, and their fixed values', (tool) => {
    const { properties = {}, required = [] } = schemas.get(tool)!;
    const rows = parameterRows(tool);
    expect([...rows.keys()].sort()).toEqual(Object.keys(properties).sort());
    expect([...rows].filter(([, cells]) => cells[2] === 'Yes').map(([name]) => name).sort()).toEqual([...required].sort());
    for (const [name, property] of Object.entries(properties)) {
      // The actions of describe_operation are listed once, under execute_batch.
      if (tool === 'describe_operation') continue;
      const row = rows.get(name)!.join(' ');
      const missing = (property.enum ?? property.items?.enum ?? []).filter((value) => !row.includes(`"${value}"`));
      expect(missing, `values of ${tool}.${name}`).toEqual([]);
    }
  });

  it('counts and lists the actions of execute_batch', () => {
    const list = /\*\*Supported Operations \((\d+) total\):\*\*\n(.*)\n/.exec(doc)!;
    expect(Number(list[1])).toBe(actions.length);
    expect(codeNames(list[2]).sort()).toEqual([...actions].sort());
    for (const m of doc.matchAll(/(\d+) actions\b/g)) expect(Number(m[1])).toBe(actions.length);
  });

  it('lists the actions that take a cell address', () => {
    const list = /These actions accept a cell address as `target` or `anchor`: (.*?)\. So do/.exec(doc)!;
    expect(codeNames(list[1]).sort()).toEqual([...CELL_ADDRESS_ACTIONS].sort());
  });

  it('lists the built-in templates', () => {
    const row = parameterRows('new_document').get('template')![3];
    const names = codeNames(row.slice(0, row.indexOf('; or the path'))).map((n) => n.replace(/"/g, ''));
    expect(names.filter((n) => n !== 'template').sort()).toEqual([...TEMPLATE_NAMES].sort());
  });

  it('explains every TOON flag', () => {
    const legend = doc.slice(doc.indexOf('## 5. TOON Grammar'), doc.indexOf('## 6. ECMA-376'));
    const shown: Record<string, string> = { span: '(spanN)', 'hidden-cover': 'hidden-cover', '\\': 'JSON escapes' };
    expect(Object.keys(TOON_FLAG_LEGEND).filter((key) => !legend.includes(shown[key] ?? `[${key}`))).toEqual([]);
  });

  it('states the size of tools/list to within a tenth', () => {
    const size = (schema: (tool: ReturnType<typeof getToolDefinitions>[number]) => unknown): number =>
      JSON.stringify({ tools: getToolDefinitions().map((t) => ({ name: t.name, description: t.description, inputSchema: schema(t) })) }).length;
    const sent = size((t) => publishedToolSchema(t));
    const whole = size((t) => compactToolSchema(t.schema));
    expect(Math.abs(stated(/about ([\d,]+) characters for all/) - sent)).toBeLessThan(sent / 10);
    expect(Math.abs(stated(/instead of about ([\d,]+) with every operation/) - whole)).toBeLessThan(whole / 10);
  });

  it('shows the fields that get_stats returns', async () => {
    const store = createMcpSessionStore();
    const tools = toolTable();
    const call = async (name: string, args: unknown) => (await tools[name].handler(store, tools[name].schema.parse(args))) as Record<string, unknown>;
    const { sessionId } = await call('new_document', {});
    const result = await call('get_stats', { sessionId });
    const sample = JSON.parse(/```json\n([\s\S]*?)\n```/.exec(section('get_stats'))![1]) as Record<string, unknown>;
    expect(Object.keys(sample).sort()).toEqual(Object.keys(result).sort());
    expect(Object.keys(sample.pageTerms as object).sort()).toEqual(Object.keys(result.pageTerms as object).sort());
  });
});
