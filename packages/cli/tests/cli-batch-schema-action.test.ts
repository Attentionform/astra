/** `astra batch --schema <action>` prints every field of one action, made from the schema that checks the operations (row 53). */
import { describe, it, expect } from 'vitest';
import { spawnSync } from 'child_process';
import * as path from 'path';
import { operationActions } from '@attentionform/astra-engine/internal';

const CLI_JS = path.resolve(__dirname, '../dist/cli.js');
const run = (args: string[]) => {
  const res = spawnSync(process.execPath, [CLI_JS, ...args], { encoding: 'utf8' });
  return { status: res.status ?? 99, stdout: res.stdout ?? '', stderr: res.stderr ?? '' };
};

describe('batch --schema <action>', () => {
  it('has a schema for every action, and each one names its action', () => {
    const actions = operationActions();
    expect(actions.length).toBeGreaterThan(20);
    for (const action of actions) {
      const r = run(['batch', '--schema', action]);
      expect(r.status, `${action}: ${r.stderr}`).toBe(0);
      const schema = JSON.parse(r.stdout) as { properties?: { action?: { const?: string } } };
      expect(schema.properties?.action?.const, action).toBe(action);
    }
  });

  it('lists every field, with the ones that are needed, of the replace action', () => {
    const schema = JSON.parse(run(['batch', '--schema', 'replace']).stdout) as { properties: Record<string, unknown>; required?: string[] };
    for (const field of ['target', 'text', 'find', 'trackChanges', 'author']) expect(Object.keys(schema.properties), field).toContain(field);
    expect(schema.required).toContain('action');
  });

  it('wraps the schema in the JSON envelope with --json, and refuses an unknown action with the list', () => {
    const envelope = JSON.parse(run(['--json', 'batch', '--schema', 'insert']).stdout) as { ok: boolean; action: string; schema: object };
    expect(envelope).toMatchObject({ ok: true, action: 'insert' });
    const bad = run(['batch', '--schema', 'nope']);
    expect(bad.status).toBe(2);
    expect(bad.stderr).toMatch(/unknown action "nope"/);
    expect(bad.stderr).toMatch(/replace, delete/);
  });

  it('knows the two operations that only the command line has, and without an action prints the examples as before', () => {
    expect(JSON.parse(run(['batch', '--schema', 'clearDoc']).stdout)).toMatchObject({ properties: { action: { const: 'clearDoc' } } });
    const examples = JSON.parse(run(['batch', '--schema']).stdout) as Record<string, unknown>;
    expect(examples.insert_paragraph).toBeDefined();
  });
});
