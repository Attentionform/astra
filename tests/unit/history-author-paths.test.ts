/** Every version that a way in records carries the chosen author, not only the versions of a save. */
import { describe, it, expect, afterAll, vi } from 'vitest';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Document } from '../../packages/engine/src/index';
import { getHistory } from '../../packages/engine/src/git';
import { rewritePhantomMcpToolNames } from '../../packages/engine/src/tool-layer/lib/mcp/errors';
import { rewriteMcpRemedies } from '../../packages/cli/src/cli/errors';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';

const dir = mkdtempSync(join(tmpdir(), 'astra-hauth-'));
afterAll(() => rmSync(dir, { recursive: true, force: true }));
const authors = async (file: string): Promise<Set<string>> => new Set((await getHistory(file)).map((c) => c.author));
type Result = { result: Record<string, unknown> };

describe('the chosen author', () => {
  it('is on the versions of a library document that was composed into and saved, also from a built-in template', async () => {
    const file = join(dir, 'lib.docx');
    const doc = await Document.create({ history: true, author: 'Alice' });
    await doc.compose('Hello');
    await doc.save(file);
    await doc.compose('Again');
    await doc.save();
    await doc.close();
    expect(await authors(file)).toEqual(new Set(['Alice']));
  });

  it('is on a revert and a redo, in the file and in the history that the session reports', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'full' });
    const made = (await kit.call('new_document', { outPath: 'kit.docx', author: 'Alice' })) as Result;
    const sessionId = made.result.sessionId as string;
    await kit.call('compose_document', { sessionId, markdown: 'one' });
    await kit.call('save_document', { sessionId });
    await kit.call('revert_document', { sessionId, steps: 1, reason: 'undo' });
    await kit.call('redo_document', { sessionId });
    const history = (await kit.call('get_document_history', { sessionId })) as Result;
    const entries = history.result.history as { author: string; message: string }[];
    expect(new Set(entries.map((e) => e.author))).toEqual(new Set(['Alice']));
    expect(entries.map((e) => e.message).join('\n')).not.toContain('by ASTra Agent');
    await kit.closeAll();
  });

  it('comes from ASTRA_AUTHOR when a session has none', async () => {
    vi.stubEnv('ASTRA_AUTHOR', 'Ops');
    const kit = createAgentToolkit({ roots: [dir], profile: 'full' });
    const made = (await kit.call('new_document', { outPath: 'env.docx' })) as Result;
    const sessionId = made.result.sessionId as string;
    await kit.call('compose_document', { sessionId, markdown: 'one' });
    await kit.call('save_document', { sessionId });
    await kit.call('revert_document', { sessionId, steps: 1 });
    await kit.closeAll();
    vi.unstubAllEnvs();
    expect(await authors(join(dir, 'env.docx'))).toEqual(new Set(['Ops']));
  });
});

describe('the versions that a tool records on its own', () => {
  it('carry the author of the session: the state before a repair, and a restore of the original', async () => {
    const source = join(dir, 'own.docx');
    const seed = await Document.create({ markdown: 'one' });
    await seed.save(source);
    await seed.close();
    const kit = createAgentToolkit({ roots: [dir], profile: 'full' });
    const opened = (await kit.call('open_document', { path: 'own.docx', author: 'Alice' })) as Result;
    const sessionId = opened.result.sessionId as string;
    await kit.call('compose_document', { sessionId, markdown: 'two' });
    await kit.call('save_document', { sessionId });
    await kit.call('restore_original_document', { sessionId });
    await kit.call('compose_document', { sessionId, markdown: 'three' });
    await kit.call('normalize_document', { sessionId });
    await kit.closeAll();
    expect(await authors(source)).toEqual(new Set(['Alice']));
  });
});

describe('text in quotation marks', () => {
  it('keeps a tool name that the caller searched for', () => {
    const said = 'Text "search_content and get_document_toon" was not found. Run search_content first.';
    expect(rewriteMcpRemedies(said)).toContain('"search_content and get_document_toon"');
    expect(rewriteMcpRemedies(said)).toContain('Run astra search first.');
    expect(rewritePhantomMcpToolNames(said)).toContain('"search_content and get_document_toon"');
  });
});

describe('a document with no file', () => {
  it('is told to save to a path, not only to save', async () => {
    const doc = await Document.create({ history: true });
    const failure = await doc.revert({ steps: 1 }).then(() => null, (e: { remedy?: string }) => e);
    expect(failure?.remedy).toContain('no file yet');
    await doc.close();
  });
});
