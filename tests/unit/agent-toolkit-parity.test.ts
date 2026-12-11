/**
 * Blind evaluation ISS-25 to ISS-29: the TypeScript toolkit and the MCP server describe the same tools with the same parameter names. The toolkit may
 * take fewer parameters than the MCP tool (`GAPS` lists each one that it does not take, and shrinks as they are added) but never a parameter of its own.
 */
import { describe, it, expect, afterAll } from 'vitest';
import { mkdtempSync, rmSync, readFileSync, writeFileSync, existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';
import type { AgentToolkit } from '@attentionform/astra-engine/agent';

const schemaOf = (name: string): { properties: Record<string, unknown> } => JSON.parse(readFileSync(join(process.cwd(), 'schemas/mcp', `${name}.json`), 'utf8')).parameters;

/** The MCP parameters that the toolkit does not take, by tool, and why. */
const GAPS: Record<string, string[]> = {
  open_document: ['sessionId', 'summaryOnly', 'allowMacros', 'validationTimeoutMs'], // ids are minted; macros are the host's choice (toolkit option allowMacros)
  new_document: ['sessionId', 'styleGuide'],
  execute_batch: ['allowedDir', 'styleGuide'], // the folder is the toolkit's roots
  compose_document: ['allowedDir', 'styleGuide'],
  import_document: ['allowedDir', 'styleGuide'],
  sanitize_document: [], // allowMacros is taken and checked against the host's option
  export_document: ['imageMode', 'assetPrefix', 'tagged_pdf', 'tagged', 'strict', 'renderer', 'allowNetworkReferences', 'showMarkup', 'requireVerifiedToc'],
  save_document: ['message', 'author', 'allowMacros', 'stripMacros', 'strict'],
};

const dir = mkdtempSync(join(tmpdir(), 'astra-toolkit-parity-'));
afterAll(() => rmSync(dir, { recursive: true, force: true }));

const ok = async (kit: AgentToolkit, name: string, args: unknown): Promise<any> => {
  const r = await kit.call(name, args);
  expect(r.ok, JSON.stringify(r)).toBe(true);
  return (r as { result: any }).result;
};

describe('the toolkit and the MCP server share parameter names', () => {
  const full = createAgentToolkit({ roots: [dir], profile: 'full' });
  for (const def of full.definitions) {
    it(def.name, () => {
      const mcp = Object.keys(schemaOf(def.name).properties);
      const mine = Object.keys((def.inputSchema as { properties: Record<string, unknown> }).properties);
      expect(mine.filter((p) => !mcp.includes(p)), `${def.name}: parameters that MCP does not have`).toEqual([]);
      const gaps = GAPS[def.name] ?? [];
      expect(mcp.filter((p) => !mine.includes(p)).sort(), `${def.name}: MCP parameters that the toolkit does not take`).toEqual([...gaps].sort());
    });
  }
});

describe('the full profile does a whole job', () => {
  it('creates in memory, composes, reads in windows, counts, exports, cleans, saves and imports', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'full', author: 'Agent' });
    const { sessionId } = await ok(kit, 'new_document', {});
    const composed = await ok(kit, 'compose_document', { sessionId, markdown: '# Plan\n\nFirst point.\n\nSecond point.\n\n| a | b |\n|---|---|\n| 1 | 2 |\n' });
    expect(composed.appliedCount).toBeGreaterThan(0);
    const stats = await ok(kit, 'get_stats', { sessionId });
    expect(stats.tables).toBeGreaterThanOrEqual(1);
    expect(stats.words).toBeGreaterThan(3);
    const found = await ok(kit, 'search_content', { sessionId, query: 'Second' });
    const id = found.matches[0].id as string;
    await ok(kit, 'execute_batch', { sessionId, operations: [{ action: 'replace', target: id, text: 'Second, changed.', trackChanges: true }] });
    const window = await ok(kit, 'inspect_document', { sessionId, fidelity: 'compact', aroundNode: id, window: 1, include: ['revisions'] });
    expect(window.toonText).toContain('Second');
    expect(JSON.stringify(window.revisions)).toContain('Agent');
    const md = await ok(kit, 'export_document', { sessionId, format: 'md' });
    expect(md.content).toContain('# Plan');
    const original = await ok(kit, 'export_document', { sessionId, format: 'markdown', view: 'original' });
    expect(original.content).toContain('Second point');
    expect(original.content).not.toContain('changed');
    const html = await ok(kit, 'export_document', { sessionId, format: 'html', outPath: 'plan.html' });
    expect(existsSync(join(dir, 'plan.html')) && html.path).toBeTruthy();
    const dirty = await ok(kit, 'normalize_document', { sessionId });
    expect(dirty.remaining).toBe(0);
    const clean = await ok(kit, 'sanitize_document', { sessionId, purgeRSIDs: true, purgeAuthors: true });
    expect(clean.dirty).toBe(true);
    const saved = await ok(kit, 'save_document', { sessionId, outPath: 'plan.docx' });
    expect(saved.dirty).toBe(false);
    // Another document takes the Markdown of a file.
    writeFileSync(join(dir, 'notes.md'), '## From a file\n\nImported text.\n');
    const second = await ok(kit, 'new_document', { outPath: 'second.docx' });
    expect(existsSync(join(dir, 'second.docx'))).toBe(true);
    await ok(kit, 'import_document', { sessionId: second.sessionId, path: 'notes.md' });
    expect((await ok(kit, 'search_content', { sessionId: second.sessionId, query: 'Imported' })).total).toBe(1);
    const again = await kit.call('new_document', { outPath: 'second.docx' });
    expect(again.ok === false && again.error.code).toBe('E_CONFLICT');
    await kit.closeAll();
  });

  it('the edit profile lists only its own actions, and says so when another is used', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'edit' });
    const describe = kit.definitions.find((d) => d.name === 'describe_operation')!;
    expect(JSON.stringify(describe.inputSchema)).not.toContain('"table"');
    const batch = kit.definitions.find((d) => d.name === 'execute_batch')!;
    expect(JSON.stringify(batch.inputSchema).length).toBeLessThan(3_500);
    const { sessionId } = await ok(kit, 'new_document', {});
    const refused = await kit.call('execute_batch', { sessionId, operations: [{ action: 'table', operation: 'addRow', target: 'x' }] });
    expect(refused.ok).toBe(false);
  });
});
