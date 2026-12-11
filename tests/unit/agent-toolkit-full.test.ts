/**
 * The `full` profile of the engine toolkit has the 22 tools of the MCP server (blind evaluation ISS-27): same tools, parameters and answers as
 * `astra mcp`, with history, revert, redo and exact-original recovery, and a document that the host holds is worked on by the host and the agent together.
 */
import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { mkdtempSync, rmSync, readFileSync, existsSync, writeFileSync } from 'node:fs';
import { createBlankDocxBuffer } from '@attentionform/astra-engine';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createAgentToolkit, type AgentToolkit } from '@attentionform/astra-engine/agent';
import { Document } from '../../packages/engine/src/index';
import { getServedToolNames } from '../../packages/mcp-server/src/index';

// A tool outcome as the tests read it: `ok` first, then the result or the error.
type Loose = { ok: boolean; result?: unknown; error?: { code: string; message: string; remedy?: string } };
const callLoose = (toolkit: AgentToolkit, name: string, args?: unknown) => toolkit.call(name, args) as Promise<Loose>;

const parity = JSON.parse(readFileSync(join(process.cwd(), 'tests/parity/agent-tools.json'), 'utf8')) as { profiles: { read: string[]; edit: string[] }; editActions: string[] };

describe('the full profile of createAgentToolkit', () => {
  let dir: string;
  let kit: AgentToolkit;
  beforeAll(() => { dir = mkdtempSync(join(tmpdir(), 'astra-mcp-kit-')); });
  afterAll(async () => { await kit?.closeAll(); rmSync(dir, { recursive: true, force: true }); });

  const ok = async (name: string, args: Record<string, unknown>) => {
    const out = await callLoose(kit, name, args);
    expect(out.ok, `${name}: ${JSON.stringify(out.error)}`).toBe(true);
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    return out.result as Record<string, any>;
  };

  it('offers every tool of the server in the full profile, and the shared lists in read and edit', () => {
    const full = createAgentToolkit({ roots: [dir], profile: 'full' });
    expect(full.definitions.map((d) => d.name).sort()).toEqual([...getServedToolNames()].sort());
    expect(full.definitions).toHaveLength(22);
    expect(createAgentToolkit({ roots: [dir], profile: 'read' }).definitions.map((d) => d.name).sort()).toEqual([...parity.profiles.read].sort());
    expect(createAgentToolkit({ roots: [dir], profile: 'edit' }).definitions.map((d) => d.name).sort()).toEqual([...parity.profiles.edit].sort());
    expect(full.asOpenAITools()[0].function.parameters).toBeTypeOf('object');
    void full.closeAll();
  });

  it('does a whole job, with history, preview, revert, redo and the original', async () => {
    kit = createAgentToolkit({ roots: [dir], profile: 'full' });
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
    const edit = createAgentToolkit({ roots: [dir], profile: 'edit' });
    const outside = await callLoose(edit, 'open_document', { path: join(tmpdir(), 'elsewhere.docx') });
    expect(outside.ok).toBe(false);
    expect(outside.error?.code).toBe('E_SANDBOX');
    const missing = await callLoose(edit, 'open_document', { path: 'nope.docx' });
    expect(missing.ok).toBe(false);
    expect(JSON.stringify(missing)).not.toContain(dir);
    const { sessionId } = (await callLoose(edit, 'new_document', { outPath: 'e.docx' })).result as { sessionId: string };
    const table = await callLoose(edit, 'execute_batch', { sessionId, operations: [{ action: 'table', target: 'x', rows: [['a']] }] });
    expect(table.error?.code).toBe('E_VALIDATION');
    expect(`${table.error?.message} ${table.error?.remedy}`).toContain('full');
    expect(parity.editActions).toContain('replace');
    expect((await callLoose(edit, 'revert_document', { sessionId })).error?.code).toBe('E_VALIDATION');
    await edit.closeAll();
  });
});

describe('a document that the host and the agent work on together', () => {
  let dir: string;
  beforeAll(() => { dir = mkdtempSync(join(tmpdir(), 'astra-share-')); });
  afterAll(() => { rmSync(dir, { recursive: true, force: true }); });

  const ok = async (kit: AgentToolkit, name: string, args: Record<string, unknown>) => {
    const out = await callLoose(kit, name, args);
    expect(out.ok, `${name}: ${JSON.stringify(out)}`).toBe(true);
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    return (out as { result: any }).result;
  };

  it('an edit by the agent is seen by the host document, and an edit by the host is seen by the agent', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'full' });
    const doc = await Document.create({ markdown: 'Host text\n' });
    const sessionId = kit.adopt(doc);
    expect(kit.document(sessionId)).toBe(doc);
    await ok(kit, 'execute_batch', { sessionId, operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'Agent text' }] });
    expect(await doc.toMarkdown()).toContain('Agent text');
    expect(doc.isDirty).toBe(true);
    await doc.addParagraph('Host again');
    expect((await ok(kit, 'search_content', { sessionId, query: 'Host again' })).total).toBe(1);
    // The host saves; the agent's tools then see a clean document, and its history starts.
    await doc.save(join(dir, 'shared.docx'));
    expect((await ok(kit, 'validate_document', { sessionId })).dirty).toBe(false);
    await kit.closeAll();
  });

  it('the document that the host holds follows a restore of the original that the agent runs', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'full' });
    const file = join(dir, 'restored.docx');
    writeFileSync(file, createBlankDocxBuffer('blank'));
    const opened = await ok(kit, 'open_document', { path: 'restored.docx' });
    const doc = kit.document(opened.sessionId)!;
    await ok(kit, 'compose_document', { sessionId: opened.sessionId, markdown: 'Agent text.\n' });
    await ok(kit, 'save_document', { sessionId: opened.sessionId });
    expect(await doc.toMarkdown()).toContain('Agent text');
    await ok(kit, 'restore_original_document', { sessionId: opened.sessionId });
    expect(await doc.toMarkdown()).not.toContain('Agent text');
    expect(doc.isDirty).toBe(false);
    await kit.closeAll();
  });

  it('the file of the document follows a save_document with another outPath (REV-02)', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'full' });
    const made = await ok(kit, 'new_document', { outPath: 'follow-a.docx' });
    const doc = kit.document(made.sessionId)!;
    expect(doc.path).toBe(join(dir, 'follow-a.docx'));
    await ok(kit, 'compose_document', { sessionId: made.sessionId, markdown: 'Moved text.\n' });
    await ok(kit, 'save_document', { sessionId: made.sessionId, outPath: 'follow-b.docx' });
    expect(doc.path).toBe(join(dir, 'follow-b.docx'));
    await doc.addParagraph('More.');
    await doc.save();
    expect(existsSync(join(dir, 'follow-b.docx'))).toBe(true);
    expect((await Document.open(join(dir, 'follow-b.docx'))).toMarkdown()).resolves.toContain('More.');
    await kit.closeAll();
  });

  it('a save by the host gives the session its file, so save_document needs no outPath (REV-02)', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'full' });
    const doc = await Document.create({ markdown: 'One\n' });
    const sid = kit.adopt(doc);
    await doc.save(join(dir, 'host-saved.docx'));
    await ok(kit, 'compose_document', { sessionId: sid, markdown: 'Two\n' });
    const saved = await ok(kit, 'save_document', { sessionId: sid });
    expect(saved.path).toBe('host-saved.docx');
    expect((await Document.open(join(dir, 'host-saved.docx'))).toMarkdown()).resolves.toContain('Two');
    await kit.closeAll();
  });

  it('with no folders, no tool or field names a path (REV-04)', async () => {
    const kit = createAgentToolkit({ profile: 'full' });
    const names = kit.definitions.map((d) => d.name);
    expect(names).not.toContain('export_original_document');
    expect(names).not.toContain('open_document');
    const byName = (n: string) => kit.definitions.find((d) => d.name === n)!;
    const fields = (n: string) => Object.keys((byName(n).inputSchema as { properties: Record<string, unknown> }).properties);
    expect(fields('visual_inspect')).not.toContain('outputDir');
    expect(fields('visual_inspect')).not.toContain('withVisual');
    expect(fields('compose_document')).not.toContain('allowedDir');
    expect(fields('execute_batch')).not.toContain('allowedDir');
    expect(byName('compose_document').description).not.toContain('allowedDir');
    expect(byName('visual_inspect').description).not.toContain('outputDir');
    // A model that asks for page images anyway is refused, so no temp path comes back.
    const made = await ok(kit, 'new_document', {});
    const refused = await callLoose(kit, 'visual_inspect', { sessionId: made.sessionId, withVisual: true });
    expect(refused.ok).toBe(false);
    expect(refused.error?.code).toBe('E_SANDBOX');
    const layout = await callLoose(kit, 'visual_inspect', { sessionId: made.sessionId });
    expect(layout.ok).toBe(true);
    await kit.closeAll();
  });

  it('page images go inside the first folder, and the result shows paths that work (REV-04)', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'full' });
    const made = await ok(kit, 'new_document', {});
    await ok(kit, 'compose_document', { sessionId: made.sessionId, markdown: '# Layout\n\nBody text.\n' });
    const seen = await callLoose(kit, 'visual_inspect', { sessionId: made.sessionId, withVisual: true, pages: [1] });
    expect(seen.ok, JSON.stringify(seen.error)).toBe(true);
    const text = JSON.stringify(seen.result);
    expect(text).toContain('.astra/pages');
    expect(text).not.toContain(tmpdir());
    expect(text).not.toContain(dir);
    expect(existsSync(join(dir, '.astra', 'pages'))).toBe(true);
    await kit.closeAll();
  }, 120_000);

  it('a session that a tool opened is a Document for the host, the same one each time', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'full' });
    const made = await ok(kit, 'new_document', {});
    const doc = kit.document(made.sessionId);
    expect(doc).toBeDefined();
    expect(kit.document(made.sessionId)).toBe(doc);
    await ok(kit, 'compose_document', { sessionId: made.sessionId, markdown: '# From the agent\n\nBody.\n' });
    expect(await doc!.toMarkdown()).toContain('From the agent');
    await ok(kit, 'close_document', { sessionId: made.sessionId });
    expect(kit.document(made.sessionId)).toBeUndefined();
    await kit.closeAll();
  });

  it('the history tools work on a document that the host adopted, from its first save on', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'full' });
    const doc = await Document.create({ markdown: 'Version one\n' });
    const sessionId = kit.adopt(doc);
    await ok(kit, 'save_document', { sessionId, outPath: 'adopted.docx', message: 'one' });
    const found = await ok(kit, 'search_content', { sessionId, query: 'Version one' });
    await ok(kit, 'execute_batch', { sessionId, operations: [{ action: 'replace', target: found.matches[0].id, text: 'Version two' }] });
    await ok(kit, 'save_document', { sessionId, message: 'two' });
    expect((await ok(kit, 'get_document_history', { sessionId })).totalCommits).toBeGreaterThanOrEqual(2);
    await ok(kit, 'revert_document', { sessionId, steps: 1 });
    expect(await doc.toMarkdown()).toContain('Version one');
    await ok(kit, 'redo_document', { sessionId });
    expect(await doc.toMarkdown()).toContain('Version two');
    await kit.closeAll();
  });

  it('calls for one document run in the order they came, even when the host sends them together', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'full' });
    const { sessionId } = await ok(kit, 'new_document', {});
    const add = (text: string) => callLoose(kit, 'execute_batch', { sessionId, operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text }] });
    const results = await Promise.all(['one', 'two', 'three', 'four'].map(add));
    expect(results.every((r) => r.ok)).toBe(true);
    const text = (await ok(kit, 'export_document', { sessionId, format: 'markdown' })).content as string;
    expect(text.indexOf('one')).toBeLessThan(text.indexOf('two'));
    expect(text.indexOf('two')).toBeLessThan(text.indexOf('three'));
    expect(text.indexOf('three')).toBeLessThan(text.indexOf('four'));
    await kit.closeAll();
  });

  it('a garbled parameter name gets the likely name in the remedy', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'edit' });
    const { sessionId } = await ok(kit, 'new_document', {});
    const found = await ok(kit, 'search_content', { sessionId, query: 'a' }).catch(() => ({ matches: [] }));
    void found;
    const out = await callLoose(kit, 'execute_batch', { sessionId, operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', textassistant: 'Hello' }] });
    expect(out.ok).toBe(false);
    const error = (out as { error: { code: string; remedy?: string } }).error;
    expect(error.code).toBe('E_VALIDATION');
    expect(error.remedy).toContain('did you mean "text"');
    await kit.closeAll();
  });

  it('a key that is a known key and its value written together says what to send', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'edit' });
    const { sessionId } = await ok(kit, 'new_document', {});
    const out = await callLoose(kit, 'execute_batch', { sessionId, operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', 'textApril 14': '' }] });
    expect(out.ok).toBe(false);
    const remedy = out.error?.remedy ?? '';
    expect(remedy).toContain('did you mean "text"');
    expect(remedy).toContain('{"text":"April 14"}');
    // The operation comes back with the key renamed, to send again as it is.
    const garbled = await callLoose(kit, 'execute_batch', { sessionId, operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', textassistant: 'April 14' }] });
    expect(garbled.error?.remedy).toContain('{"action":"insert","type":"paragraph","anchor":"end","position":"after","text":"April 14"}');
    // The key has a value of its own: the rest of the key is not guessed to be the value.
    const withValue = await callLoose(kit, 'execute_batch', { sessionId, operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', textReplacement: 'x' }] });
    expect(withValue.error?.remedy ?? '').not.toContain('is the value');
    expect(withValue.error?.remedy ?? '').toContain('"text":"x"');
    // A key that only looks like a known one (no value joined to it) gets no such sentence.
    const plain = await callLoose(kit, 'execute_batch', { sessionId, operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', txet: 'Hello' }] });
    expect(plain.error?.remedy ?? '').not.toContain('is the value');
    await kit.closeAll();
  });

  it('a toolkit with no folders names no path, and still has the tools that need none', async () => {
    const kit = createAgentToolkit({ profile: 'full' });
    const names = kit.definitions.map((d) => d.name);
    for (const gone of ['open_document', 'save_document', 'import_document']) expect(names).not.toContain(gone);
    expect(names).toContain('export_document');
    const made = kit.definitions.find((d) => d.name === 'new_document')!;
    expect(Object.keys((made.inputSchema as { properties: object }).properties)).not.toContain('outPath');
    const exported = kit.definitions.find((d) => d.name === 'export_document')!;
    expect(JSON.stringify(exported.inputSchema)).not.toContain('pdf');
    const refused = await callLoose(kit, 'new_document', { outPath: 'x.docx' });
    expect(refused.ok).toBe(false);
    expect((refused as { error: { code: string } }).error.code).toBe('E_SANDBOX');
    await kit.closeAll();
  });
});
