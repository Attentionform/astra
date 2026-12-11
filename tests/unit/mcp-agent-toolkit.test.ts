/**
 * The 22 tools of the MCP server as a toolkit in the process (blind evaluation ISS-27): same tools, parameters and answers as `astra mcp`,
 * with history, revert, redo and exact-original recovery, none of which the lighter engine toolkit has.
 */
import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { mkdtempSync, rmSync, readFileSync, existsSync, writeFileSync } from 'node:fs';
import { createBlankDocxBuffer } from '@attentionform/astra-engine';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createMcpAgentToolkit, getServedToolNames, type McpAgentToolkit } from '../../packages/mcp-server/src/index';

const parity = JSON.parse(readFileSync(join(process.cwd(), 'tests/parity/agent-tools.json'), 'utf8')) as { profiles: { read: string[]; edit: string[] }; editActions: string[] };

describe('createMcpAgentToolkit', () => {
  let dir: string;
  let kit: McpAgentToolkit;
  beforeAll(() => { dir = mkdtempSync(join(tmpdir(), 'astra-mcp-kit-')); });
  afterAll(async () => { await kit?.closeAll(); rmSync(dir, { recursive: true, force: true }); });

  const ok = async (name: string, args: Record<string, unknown>) => {
    const out = await kit.call(name, args);
    expect(out.ok, `${name}: ${JSON.stringify(out.error)}`).toBe(true);
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    return out.result as Record<string, any>;
  };

  it('offers every tool of the server in the full profile, and the shared lists in read and edit', () => {
    const full = createMcpAgentToolkit({ roots: [dir], profile: 'full' });
    expect(full.definitions.map((d) => d.name).sort()).toEqual([...getServedToolNames()].sort());
    expect(full.definitions).toHaveLength(22);
    expect(createMcpAgentToolkit({ roots: [dir], profile: 'read' }).definitions.map((d) => d.name).sort()).toEqual([...parity.profiles.read].sort());
    expect(createMcpAgentToolkit({ roots: [dir], profile: 'edit' }).definitions.map((d) => d.name).sort()).toEqual([...parity.profiles.edit].sort());
    expect(full.asOpenAITools()[0].function.parameters).toBeTypeOf('object');
    expect(() => createMcpAgentToolkit({ roots: [] })).toThrow(/roots/);
    void full.closeAll();
  });

  it('does a whole job, with history, preview, revert, redo and the original', async () => {
    kit = createMcpAgentToolkit({ roots: [dir], profile: 'full' });
    // A file that came from outside ASTra: its exact bytes are kept as the original when ASTra first opens it.
    writeFileSync(join(dir, 'job.docx'), createBlankDocxBuffer('blank'));
    const sessionId = (await ok('open_document', { path: 'job.docx' })).sessionId as string;
    await ok('compose_document', { sessionId, markdown: '# Plan\n\nFirst version.\n' });
    await ok('save_document', { sessionId, message: 'first' });
    const found = await ok('search_content', { sessionId, query: 'First version' });
    const target = found.matches[0].id as string;
    await ok('execute_batch', { sessionId, operations: [{ action: 'replace', target, text: 'Second version.' }] });
    await ok('save_document', { sessionId, message: 'second' });
    const history = await ok('get_document_history', { sessionId });
    expect(history.entries?.length ?? history.history?.length ?? 0).toBeGreaterThanOrEqual(2);
    const preview = await ok('preview_revert', { sessionId, steps: 1 });
    expect(JSON.stringify(preview)).toMatch(/First version|Second version/);
    await ok('revert_document', { sessionId, steps: 1 });
    expect(JSON.stringify(await ok('inspect_document', { sessionId }))).toContain('First version');
    await ok('redo_document', { sessionId });
    expect(JSON.stringify(await ok('inspect_document', { sessionId }))).toContain('Second version');
    const original = await ok('export_original_document', { sessionId, outPath: 'original.docx' });
    expect(original.ok).toBe(true);
    expect(existsSync(join(dir, 'original.docx'))).toBe(true);
    await ok('close_document', { sessionId });
  });

  it('keeps the model inside its folders and away from host paths, and holds the edit profile to four actions', async () => {
    const edit = createMcpAgentToolkit({ roots: [dir], profile: 'edit' });
    const outside = await edit.call('open_document', { path: join(tmpdir(), 'elsewhere.docx') });
    expect(outside.ok).toBe(false);
    expect(outside.error?.code).toBe('E_SANDBOX');
    const missing = await edit.call('open_document', { path: 'nope.docx' });
    expect(missing.ok).toBe(false);
    expect(JSON.stringify(missing)).not.toContain(dir);
    const { sessionId } = (await edit.call('new_document', { outPath: 'e.docx' })).result as { sessionId: string };
    const table = await edit.call('execute_batch', { sessionId, operations: [{ action: 'table', target: 'x', rows: [['a']] }] });
    expect(table.error?.code).toBe('E_VALIDATION');
    expect(`${table.error?.message} ${table.error?.remedy}`).toContain('full');
    expect(parity.editActions).toContain('replace');
    expect((await edit.call('revert_document', { sessionId })).error?.code).toBe('E_VALIDATION');
    await edit.closeAll();
  });
});
