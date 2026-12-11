import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { mkdtempSync, rmSync, existsSync, symlinkSync, mkdirSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';
import type { AgentToolkit } from '@attentionform/astra-engine/agent';
import { Document } from '../../packages/engine/src/index';
import parity from '../parity/agent-tools.json';

let dir: string;
let outside: string;
beforeAll(() => {
  dir = mkdtempSync(join(tmpdir(), 'astra-agent-'));
  outside = mkdtempSync(join(tmpdir(), 'astra-agent-out-'));
});
afterAll(() => {
  rmSync(dir, { recursive: true, force: true });
  rmSync(outside, { recursive: true, force: true });
});

const ok = async (kit: AgentToolkit, name: string, args: unknown): Promise<any> => {
  const r = await kit.call(name, args);
  expect(r.ok, JSON.stringify(r)).toBe(true);
  return (r as { result: any }).result;
};
const bad = async (kit: AgentToolkit, name: string, args: unknown): Promise<any> => {
  const r = await kit.call(name, args);
  expect(r.ok, JSON.stringify(r)).toBe(false);
  return (r as { error: any }).error;
};

/** A new document with `markdown`, made by the host and given to the agent (the edit profile has no compose_document). */
const adoptMd = async (kit: AgentToolkit, markdown: string): Promise<{ sessionId: string }> => ({ sessionId: kit.adopt(await Document.create({ markdown })) });

describe('tool lists by profile (row 40)', () => {
  it('the profiles grow, and the read profile is small', () => {
    const size = (profile: 'read' | 'edit' | 'full') => JSON.stringify(createAgentToolkit({ roots: [dir], profile }).definitions).length;
    const [read, edit, full] = [size('read'), size('edit'), size('full')];
    expect(read).toBeLessThan(edit);
    expect(edit).toBeLessThan(full);
    // The tools are the MCP tools, with their descriptions: four of them are a little under 2 000 tokens.
    expect(read).toBeLessThan(8_000);
    expect(createAgentToolkit({ roots: [dir], profile: 'read' }).definitions.map((d) => d.name)).toEqual(['open_document', 'inspect_document', 'search_content', 'close_document']);
  });

  it('open_document is not offered without roots, and the tools come as Anthropic and OpenAI tools', () => {
    const kit = createAgentToolkit({ profile: 'edit' });
    expect(kit.definitions.map((d) => d.name)).not.toContain('open_document');
    // No tool names a file without roots: the host saves what it adopted, so save_document is not offered either.
    expect(kit.definitions.map((d) => d.name)).not.toContain('save_document');
    const withRoots = createAgentToolkit({ roots: [dir] });
    expect(withRoots.asAnthropicTools()[0]).toMatchObject({ name: 'open_document', input_schema: { type: 'object' } });
    expect(withRoots.asOpenAITools()[0]).toMatchObject({ type: 'function', function: { name: 'open_document', parameters: { type: 'object' } } });
  });
});

describe('a whole job through the tools', () => {
  it('creates, reads, searches, edits, tracks, validates, saves, closes and reopens', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'edit', author: 'Agent' });
    const made = await adoptMd(kit, '# Contract\n\nAcme pays Acme.\n\nSecond paragraph.\n');
    const sessionId = made.sessionId as string;
    expect(sessionId).toMatch(/^sess_/);
    const text = (await ok(kit, 'inspect_document', { sessionId, fidelity: 'standard' })).toonText as string;
    expect(text).toContain('Acme pays Acme');
    const found = await ok(kit, 'search_content', { sessionId, query: 'Second' });
    expect(found.total).toBe(1);
    const nodeId = found.matches[0].id as string;
    const dry = await ok(kit, 'execute_batch', { sessionId, dryRun: true, operations: [{ action: 'replace', target: nodeId, text: 'Changed.' }] });
    expect(dry.dryRun).toBe(true);
    expect((await ok(kit, 'search_content', { sessionId, query: 'Changed' })).total).toBe(0);
    const applied = await ok(kit, 'execute_batch', { sessionId, operations: [{ action: 'replace', target: nodeId, text: 'Changed.', trackChanges: true }] });
    expect(applied.appliedCount).toBe(1);
    expect(applied.revisionsPending).toBeGreaterThan(0);
    const checked = await ok(kit, 'validate_document', { sessionId });
    expect(checked).toMatchObject({ validation: { valid: true, errorCount: 0 }, dirty: true });
    const saved = await ok(kit, 'save_document', { sessionId, outPath: 'contract.docx' });
    expect(existsSync(join(dir, 'contract.docx'))).toBe(true);
    expect(saved.path).toBe('contract.docx');
    await ok(kit, 'close_document', { sessionId });
    expect((await bad(kit, 'inspect_document', { sessionId })).code).toBe('E_SESSION');
    const reopened = await ok(kit, 'open_document', { path: join(dir, 'contract.docx') });
    expect((await ok(kit, 'inspect_document', { sessionId: reopened.sessionId, fidelity: 'outline' })).toonText).toContain('Contract');
    await kit.closeAll();
  });

  it('a failed batch is an outcome with the errors, and the document is unchanged', async () => {
    const kit = createAgentToolkit({ roots: [dir] });
    const { sessionId } = await adoptMd(kit, 'Alpha\n');
    const error = await bad(kit, 'execute_batch', { sessionId, operations: [{ action: 'replace', target: 'no-such-id', text: 'x' }] });
    expect(error.code).toBe('E_VALIDATION');
    expect(JSON.stringify(error.details)).toContain('operationIndex');
    expect((await ok(kit, 'search_content', { sessionId, query: 'Alpha' })).total).toBe(1);
    await kit.closeAll();
  });

  it('adopt gives the agent a document that the host opened, and the host reads it back', async () => {
    const kit = createAgentToolkit({ profile: 'full' });
    const doc = await Document.create({ markdown: 'Host text\n' });
    const sessionId = kit.adopt(doc);
    await ok(kit, 'execute_batch', { sessionId, operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'Agent text' }] });
    expect(kit.document(sessionId)).toBe(doc);
    expect((await ok(kit, 'export_document', { sessionId, format: 'markdown' })).content).toContain('Agent text');
    await kit.closeAll();
  });
});

describe('profiles and arguments are enforced', () => {
  it('the read profile has no edit tool, and the edit profile refuses an operation of the full profile', async () => {
    const read = createAgentToolkit({ roots: [dir], profile: 'read' });
    expect((await bad(read, 'execute_batch', { sessionId: 'x', operations: [] })).code).toBe('E_VALIDATION');
    const edit = createAgentToolkit({ roots: [dir], profile: 'edit' });
    const { sessionId } = await ok(edit, 'new_document', {});
    const refused = await bad(edit, 'execute_batch', { sessionId, operations: [{ action: 'section', operation: 'insert' }] });
    expect(refused.code).toBe('E_VALIDATION');
    await edit.closeAll();
  });

  it('wrong arguments are E_VALIDATION with a remedy, an unknown session is E_SESSION, and the session limit is E_QUOTA', async () => {
    const kit = createAgentToolkit({ roots: [dir], maxSessions: 1 });
    expect((await bad(kit, 'inspect_document', { sessionId: 'sess_nope', fidelity: 'huge' })).code).toBe('E_VALIDATION');
    const state = await bad(kit, 'inspect_document', { sessionId: 'sess_nope' });
    expect(state.code).toBe('E_SESSION');
    expect(state.remedy).toMatch(/open_document|new_document/);
    expect((await bad(kit, 'inspect_document', { sessionId: 'x', extra: 1 })).code).toBe('E_VALIDATION');
    // A document without unsaved edits makes room for the next one (the result says which one was closed); one with unsaved edits is never dropped.
    const first = await ok(kit, 'new_document', {});
    expect((await ok(kit, 'new_document', {})).evicted ?? []).toContain(first.sessionId);
    const second = await ok(kit, 'new_document', {});
    await ok(kit, 'execute_batch', { sessionId: second.sessionId, operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'Unsaved.' }] });
    const full = await bad(kit, 'new_document', {});
    expect(full.code).toBe('E_QUOTA');
    expect(full.remedy).toBeTruthy();
    await kit.closeAll();
  });
});

describe('the path sandbox', () => {
  it('refuses a path outside the roots, a link out of them, a hidden name and a wrong extension', async () => {
    writeFileSync(join(outside, 'secret.docx'), 'x');
    mkdirSync(join(dir, 'sub'), { recursive: true });
    symlinkSync(outside, join(dir, 'sub', 'link'), 'dir');
    const kit = createAgentToolkit({ roots: [dir] });
    for (const [p, code] of [
      [join(outside, 'secret.docx'), 'E_SANDBOX'],
      ['sub/link/secret.docx', 'E_SANDBOX'],
      ['../escape.docx', 'E_SANDBOX'],
      ['.hidden/a.docx', 'E_SANDBOX'],
      ['notes.txt', 'E_VALIDATION'],
      ['a\0b.docx', 'E_SANDBOX'],
    ] as const) {
      expect((await bad(kit, 'open_document', { path: p })).code, p).toBe(code);
    }
    const { sessionId } = await ok(kit, 'new_document', {});
    expect((await bad(kit, 'save_document', { sessionId, outPath: join(outside, 'out.docx') })).code).toBe('E_SANDBOX');
    expect(existsSync(join(outside, 'out.docx'))).toBe(false);
    // Blind evaluation ISS-33: a link inside the folder whose target is missing (a write would replace the link with a file) is refused too.
    symlinkSync(join(outside, 'not-there.docx'), join(dir, 'dangling.docx'));
    expect((await bad(kit, 'save_document', { sessionId, outPath: 'dangling.docx' })).code).toBe('E_SANDBOX');
    expect((await bad(kit, 'new_document', { outPath: 'dangling.docx' })).code).toBe('E_SANDBOX');
    expect(existsSync(join(outside, 'not-there.docx'))).toBe(false);
    await kit.closeAll();
  });
});

describe('no roots and several roots (round 2 review)', () => {
  const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64');

  it('save_document is refused without roots (it is not offered), and the host saves an adopted document itself', async () => {
    const kit = createAgentToolkit({ profile: 'edit' });
    const sessionId = kit.adopt(await Document.create({ markdown: 'Host text\n' }));
    const refused = await bad(kit, 'save_document', { sessionId, outPath: 'escape.docx' });
    expect(refused.code).toBe('E_VALIDATION');
    expect(refused.message).toContain('not available');
    const pathless = await bad(kit, 'save_document', { sessionId });
    expect(pathless.code).toBe('E_VALIDATION');
    await kit.closeAll();
  });

  it('an image is inserted from the folder that allowedDir names, in either root, and never from outside the roots', async () => {
    const a = mkdtempSync(join(tmpdir(), 'astra-root-a-'));
    const b = mkdtempSync(join(tmpdir(), 'astra-root-b-'));
    try {
      writeFileSync(join(a, 'a.png'), PNG);
      writeFileSync(join(b, 'b.png'), PNG);
      const kit = createAgentToolkit({ roots: [a, b], profile: 'full' });
      const { sessionId } = await adoptMd(kit, 'Text\n');
      const image = (filePath: string) => ({ action: 'image', operation: 'insert', anchor: 'end', filePath, width: 914400, height: 914400 });
      await ok(kit, 'execute_batch', { sessionId, allowedDir: b, operations: [image('b.png')] });
      await ok(kit, 'execute_batch', { sessionId, allowedDir: a, operations: [image('a.png')] });
      // A document that was not opened from a file has no folder of its own: the call must name one.
      const unnamed = await bad(kit, 'execute_batch', { sessionId, operations: [image('a.png')] });
      expect(unnamed.code).toBe('E_SANDBOX');
      expect(unnamed.remedy).toContain('allowedDir');
      const outside_ = await bad(kit, 'execute_batch', { sessionId, allowedDir: outside, operations: [image('x.png')] });
      expect(outside_.code).toBe('E_SANDBOX');
      await kit.closeAll();
    } finally {
      rmSync(a, { recursive: true, force: true });
      rmSync(b, { recursive: true, force: true });
    }
  });
});

// Blind evaluation ISS-24: the model must not learn where the host keeps its folders. Results show paths relative to
// the allowed folders (and those paths work when passed back); errors name no host path at all.
describe('no host path reaches the model', () => {
  const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64');

  it('errors and results hold no absolute path, and the relative paths they show work', async () => {
    const a = mkdtempSync(join(tmpdir(), 'astra-hide-a-'));
    const b = mkdtempSync(join(tmpdir(), 'astra-hide-b-'));
    try {
      writeFileSync(join(a, 'a.png'), PNG);
      writeFileSync(join(b, 'b.png'), PNG);
      const kit = createAgentToolkit({ roots: [a, b], profile: 'full' });
      const seen: string[] = [];
      const call = async (name: string, args: unknown) => {
        const r = await kit.call(name, args);
        seen.push(JSON.stringify(r));
        return r as any;
      };
      for (const p of ['../outside/secret.docx', join(outside, 'secret.docx'), 'missing.docx', '%2e%2e%2fx.docx', 'file:///etc/passwd.docx']) {
        expect((await call('open_document', { path: p })).ok, p).toBe(false);
      }
      const { sessionId } = (await adoptMd(kit, 'Text\n'));
      const image = (filePath: string) => ({ action: 'image', operation: 'insert', anchor: 'end', filePath, width: 914400, height: 914400 });
      expect((await call('execute_batch', { sessionId, allowedDir: outside, operations: [image('x.png')] })).ok).toBe(false);
      expect((await call('execute_batch', { sessionId, operations: [image('b.png')] })).ok).toBe(false);
      // A relative folder is found in the root that holds it; the image is read from it.
      expect((await call('execute_batch', { sessionId, allowedDir: b, operations: [image('b.png')] })).ok).toBe(true);
      const saved = await call('save_document', { sessionId, outPath: 'sub/out.docx' });
      expect(saved.result.path).toBe(join('sub', 'out.docx'));
      await call('close_document', { sessionId });
      // The path a result showed opens the same file.
      const reopened = await call('open_document', { path: saved.result.path });
      expect(reopened.ok).toBe(true);
      const everything = seen.join('\n');
      for (const host of [a, b, outside, tmpdir()]) expect(everything).not.toContain(host);
      expect(everything).not.toMatch(/"(?:\/|[A-Za-z]:\\\\)[^"]*"/);
      await kit.closeAll();
    } finally {
      rmSync(a, { recursive: true, force: true });
      rmSync(b, { recursive: true, force: true });
    }
  });

  it('an error that quotes a host path stays a well-formed outcome', async () => {
    const kit = createAgentToolkit({ roots: [dir] });
    // The engine quotes the path it could not find; a redaction must not break the quotes around it.
    const outcome = await kit.call('open_document', { path: join(outside, 'quoted "name".docx') });
    expect(outcome.ok).toBe(false);
    expect(JSON.stringify(outcome)).not.toContain(outside);
    await kit.closeAll();
  });

  it('document text that names a path is not changed in a result', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'edit' });
    const { sessionId } = await adoptMd(kit, 'Install to /usr/local/bin and C:\\Tools.\n');
    const text = (await ok(kit, 'inspect_document', { sessionId, fidelity: 'standard' })).toonText as string;
    expect(text).toContain('/usr/local/bin');
    await kit.closeAll();
  });
});

describe('the same contract as Python astra.agent_tools() (tests/parity/agent-tools.json)', () => {
  it('read and edit offer exactly the tools of the shared list, and full holds every tool of edit', () => {
    for (const profile of ['read', 'edit'] as const) {
      expect(createAgentToolkit({ roots: [dir], profile }).definitions.map((d) => d.name).sort()).toEqual([...parity.profiles[profile]].sort());
    }
    const full = createAgentToolkit({ roots: [dir], profile: 'full' }).definitions.map((d) => d.name);
    for (const name of parity.profiles.edit) expect(full).toContain(name);
  });

  it('the edit profile refuses an action outside the shared list, with the shared code and wording', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'edit' });
    const created = await adoptMd(kit, 'Text\n');
    const error = await bad(kit, 'execute_batch', { sessionId: created.sessionId, operations: parity.refusedInEditAndRead.operations });
    expect(error.code).toBe(parity.refusedInEditAndRead.code);
    for (const action of parity.refusedInEditAndRead.textMentions) expect(`${error.message} ${error.remedy ?? ''}`).toContain(action);
    const allowed = parity.editActions.map((action) => ({ action }));
    expect(allowed.length).toBe(4);
    await kit.closeAll();
  });

  it('describe_operation answers as the MCP tool does, and needs no document', async () => {
    const kit = createAgentToolkit({ profile: 'edit' });
    const answer = await ok(kit, 'describe_operation', { action: 'insert' });
    expect(answer).toMatchObject({ ok: true, action: 'insert' });
    expect(answer.schema.properties.type).toBeDefined();
    expect(Object.keys(answer.examples).length).toBeGreaterThan(0);
    expect((await bad(kit, 'describe_operation', { action: 'no-such-action' })).code).toBe('E_VALIDATION');
  });

  it('names the full profile when the edit profile is asked for a table (blind evaluation ISS-28)', async () => {
    const kit = createAgentToolkit({ profile: 'edit' });
    const { sessionId } = await ok(kit, 'new_document', {});
    const refused = await bad(kit, 'execute_batch', { sessionId, operations: [{ action: 'table', target: 'x', rows: [['a']] }] });
    expect(refused.code).toBe('E_VALIDATION');
    expect(`${refused.message} ${refused.remedy}`).toMatch(/full/);
    const described = await bad(kit, 'describe_operation', { action: 'table' });
    expect(`${described.message} ${described.remedy}`).toMatch(/full|profile/);
    await kit.closeAll();
  });
});
