/** Every version in a history carries the author that was chosen for the session, the first one too, unless a save names another. */
import { describe, it, expect, afterAll, vi } from 'vitest';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';
import { Document } from '../../packages/engine/src/index';
import { getHistory } from '../../packages/engine/src/git';
import { run } from '../../packages/cli/src/cli';

const dir = mkdtempSync(join(tmpdir(), 'astra-author-'));
afterAll(() => rmSync(dir, { recursive: true, force: true }));
const authors = async (file: string) => (await getHistory(file)).map((entry) => entry.author);

describe('the author of history entries', () => {
  it('a library document', async () => {
    const file = join(dir, 'sdk.docx');
    const doc = await Document.create({ author: 'Legal Ops', history: true });
    await doc.addParagraph('one');
    await doc.save(file);
    await doc.addParagraph('two');
    await doc.save();
    await doc.close();
    const all = await authors(file);
    expect(all.length).toBeGreaterThan(1);
    expect(new Set(all)).toEqual(new Set(['Legal Ops']));
  });

  it('a tool session, and a save that names another', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'full', author: 'Legal Ops' });
    const made = await kit.call('new_document', { outPath: 'tool.docx' });
    const sessionId = (made as { result: { sessionId: string } }).result.sessionId;
    await kit.call('compose_document', { sessionId, markdown: 'one' });
    await kit.call('save_document', { sessionId });
    await kit.call('compose_document', { sessionId, markdown: 'two' });
    await kit.call('save_document', { sessionId, author: 'Second Reader' });
    await kit.call('revert_document', { sessionId, steps: 1 });
    await kit.closeAll();
    const all = await authors(join(dir, 'tool.docx'));
    expect(all[0]).toBe('Legal Ops');
    expect(all[1]).toBe('Second Reader');
    expect(new Set(all.slice(2))).toEqual(new Set(['Legal Ops']));
  });

  it('the command line with --author', async () => {
    vi.spyOn(console, 'log').mockImplementation(() => undefined);
    vi.spyOn(console, 'error').mockImplementation(() => undefined);
    const file = join(dir, 'cli.docx');
    await run(['create', file]);
    vi.stubEnv('ASTRA_AUTHOR', 'Legal Ops');
    await run(['history', file, '--init']);
    vi.unstubAllEnvs();
    await run(['append', file, 'one', '--author', 'Legal Ops']);
    vi.restoreAllMocks();
    expect(new Set(await authors(file))).toEqual(new Set(['Legal Ops']));
  });
});
