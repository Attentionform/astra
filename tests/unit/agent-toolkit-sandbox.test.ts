/**
 * What an agent can reach through the toolkit is the folders its host named, and nothing else: not the default folders of the server (./documents and
 * the temporary folder), not `ASTRA_EXTRA_DOC_ROOTS`, not a link that leads out. With `roots: []` it reaches no file at all.
 */
import { describe, it, expect, beforeAll, afterAll, afterEach } from 'vitest';
import { mkdtempSync, rmSync, writeFileSync, symlinkSync, readFileSync, readdirSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createAgentToolkit, type AgentToolkit, type AgentToolkitOptions } from '@attentionform/astra-engine/agent';
import { Document } from '../../packages/engine/src/index';

let mine: string;
let other: string;
const variable = process.env.ASTRA_EXTRA_DOC_ROOTS;

beforeAll(async () => {
  mine = mkdtempSync(join(tmpdir(), 'astra-mine-'));
  other = mkdtempSync(join(tmpdir(), 'astra-other-'));
  const secret = await Document.create({ markdown: 'Price floor of the other tenant: 80.' });
  await secret.save(join(other, 'secret.docx'));
  await secret.save(join(mine, 'mine.docx'));
  await secret.close();
  writeFileSync(join(other, 'guide.md'), '---\nname: theirs\n---\n');
  writeFileSync(join(mine, 'template.md'), `---\ntemplate: blank\nstyle-guide: ${join(other, 'guide.md')}\n---\n# Title\n`);
  writeFileSync(join(other, 'pic.png'), Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M/wHwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64'));
  symlinkSync(join(other, 'secret.docx'), join(mine, 'link.docx'));
});
afterAll(() => {
  rmSync(mine, { recursive: true, force: true });
  rmSync(other, { recursive: true, force: true });
});
afterEach(() => {
  if (variable === undefined) delete process.env.ASTRA_EXTRA_DOC_ROOTS;
  else process.env.ASTRA_EXTRA_DOC_ROOTS = variable;
});

async function refused(kit: AgentToolkit, name: string, args: unknown): Promise<string> {
  const reply = await kit.call(name, args);
  expect(reply.ok, JSON.stringify(reply)).toBe(false);
  const error = (reply as { error: { code: string; message: string; remedy?: string } }).error;
  const said = `${error.message} ${error.remedy ?? ''}`;
  expect(said).not.toContain(other);
  expect(said).not.toContain('price floor');
  return error.code;
}

const full = (options: AgentToolkitOptions) => createAgentToolkit({ profile: 'full', ...options });

describe('a toolkit with no folders', () => {
  for (const env of [false, true]) {
    it(`reads no file of the host${env ? ', also when ASTRA_EXTRA_DOC_ROOTS names the folder' : ''}`, async () => {
      if (env) process.env.ASTRA_EXTRA_DOC_ROOTS = other;
      else delete process.env.ASTRA_EXTRA_DOC_ROOTS;
      const kit = full({ roots: [] });
      expect(await refused(kit, 'new_document', { template: join(other, 'secret.docx') })).toBe('E_SANDBOX');
      expect(await refused(kit, 'new_document', { styleGuide: join(other, 'guide.md') })).toBe('E_SANDBOX');
      const made = await kit.call('new_document', { template: 'report' });
      expect(made.ok, JSON.stringify(made)).toBe(true);
      const sessionId = (made as { result: { sessionId: string } }).result.sessionId;
      await refused(kit, 'execute_batch', { sessionId, operations: [{ action: 'image', operation: 'insert', anchorNodeId: 'end', filePath: join(other, 'pic.png') }] });
      // What needs no file still works.
      expect((await kit.call('compose_document', { sessionId, markdown: '# Hello' })).ok).toBe(true);
      expect((await kit.call('export_document', { sessionId, format: 'markdown' })).ok).toBe(true);
    });
  }
});

describe('a toolkit with folders', () => {
  it('reads a template inside them, by a relative name', async () => {
    const made = await full({ roots: [mine] }).call('new_document', { template: 'mine.docx' });
    expect(made.ok, JSON.stringify(made)).toBe(true);
    expect(JSON.stringify(made)).not.toContain(mine);
  });

  it('refuses what lies outside them, also when ASTRA_EXTRA_DOC_ROOTS names that folder', async () => {
    process.env.ASTRA_EXTRA_DOC_ROOTS = other;
    const kit = full({ roots: [mine] });
    expect(await refused(kit, 'open_document', { path: join(other, 'secret.docx') })).toBe('E_SANDBOX');
    expect(await refused(kit, 'new_document', { template: join(other, 'secret.docx') })).toBe('E_SANDBOX');
    expect(await refused(kit, 'new_document', { template: `../${other.split('/').pop()}/secret.docx` })).toBe('E_SANDBOX');
    expect(await refused(kit, 'new_document', { styleGuide: join(other, 'guide.md') })).toBe('E_SANDBOX');
    await refused(kit, 'new_document', { template: 'template.md' });
  });

  it('does not follow a link that leads out', async () => {
    const kit = full({ roots: [mine] });
    expect(await refused(kit, 'open_document', { path: 'link.docx' })).toBe('E_SANDBOX');
    expect(await refused(kit, 'new_document', { template: 'link.docx' })).toBe('E_SANDBOX');
    expect(readFileSync(join(other, 'secret.docx')).length).toBeGreaterThan(0);
  });
});

describe('a document that the host handed over from another folder', () => {
  for (const folders of [0, 1]) {
    it(`does not open that folder to the agent (${folders} roots)`, async () => {
      const kit = full({ roots: folders ? [mine] : [] });
      const held = await Document.open(join(other, 'secret.docx'));
      const sessionId = kit.adopt(held);
      for (const filePath of ['pic.png', join(other, 'pic.png'), `../${other.split('/').pop()}/pic.png`]) {
        expect(await refused(kit, 'execute_batch', { sessionId, operations: [{ action: 'image', operation: 'insert', anchor: 'end', filePath }] })).toBe('E_SANDBOX');
      }
      await held.close();
    });
  }

  it('a style guide warning names no root folder', async () => {
    writeFileSync(join(mine, 'logo.md'), '---\nname: l\nlogo: ../nowhere/logo.png\n---\n');
    const reply = await full({ roots: [mine] }).call('new_document', { styleGuide: 'logo.md' });
    expect(JSON.stringify(reply)).not.toContain(mine);
  });
});

describe('the history of a document handed over from another folder', () => {
  for (const folders of [0, 1]) {
    it(`is out of the agent's reach, and the file stays as it is (${folders} roots)`, async () => {
      const file = join(other, `kept-${folders}.docx`);
      const held = await Document.create({ markdown: 'First.' });
      await held.save(file);
      await held.close();
      const host = await Document.open(file, { history: true });
      await host.addParagraph('Second.');
      await host.save();
      await host.addParagraph('Third.');
      await host.save();
      const before = readFileSync(file);
      const kit = full({ roots: folders ? [mine] : [] });
      const sessionId = kit.adopt(host);
      for (const [name, args] of [['get_document_history', {}], ['preview_revert', { steps: 1 }], ['revert_document', { steps: 1 }], ['redo_document', {}], ['export_original_document', { outPath: 'x.docx' }], ['restore_original_document', {}]] as const) {
        const reply = await kit.call(name, { sessionId, ...args });
        expect(reply.ok, `${name}: ${JSON.stringify(reply)}`).toBe(false);
        expect(JSON.stringify(reply), name).not.toContain(other);
      }
      expect(readFileSync(file).equals(before)).toBe(true);
      // The document itself was handed over, so editing it stays possible.
      expect((await kit.call('execute_batch', { sessionId, operations: [{ action: 'insert', anchor: 'end', type: 'paragraph', text: 'By the agent.' }] })).ok).toBe(true);
      await host.close();
    });
  }
});

describe('every tool on a document handed over from another folder', () => {
  /** Every file below a folder with its bytes, so that any write, new file or new history commit shows. */
  const snapshot = (folder: string): Record<string, string> => {
    const seen: Record<string, string> = {};
    const walk = (at: string) => {
      for (const entry of readdirSync(at, { withFileTypes: true })) {
        const full = join(at, entry.name);
        if (entry.isDirectory()) walk(full);
        else if (entry.isFile()) seen[full.slice(folder.length + 1)] = readFileSync(full).toString('base64');
      }
    };
    walk(folder);
    return seen;
  };

  for (const folders of [0, 1]) {
    it(`leaves that folder alone and says nothing about it (${folders} roots)`, async () => {
      const elsewhere = mkdtempSync(join(tmpdir(), 'astra-agent-held-'));
      const file = join(elsewhere, 'held.docx');
      const made = await Document.create({ markdown: '# Title\n\nFirst.' });
      await made.save(file);
      await made.close();
      const host = await Document.open(file, { history: true });
      await host.addParagraph('Second.');
      await host.save();
      // Another program changed the file since: a save would have something to say about it.
      writeFileSync(file, Buffer.concat([readFileSync(file), Buffer.from('x')]));
      const before = snapshot(elsewhere);
      const kit = full({ roots: folders ? [mine] : [] });
      const sessionId = kit.adopt(host);
      const calls: [string, Record<string, unknown>][] = [
        ['normalize_document', {}],
        ['sanitize_document', { profile: 'recipient' }],
        ['save_document', {}],
        ['save_document', { overwrite: true }],
        ['export_document', { format: 'pdf' }],
        ['export_document', { format: 'markdown' }],
        ['export_audit_trail', {}],
        ['visual_inspect', {}],
        ['compose_document', { markdown: 'Third.' }],
        ['inspect_document', {}],
        ['get_stats', {}],
        ['validate_document', {}],
        ['close_document', {}],
      ];
      for (const [name, args] of calls) {
        const reply = JSON.stringify(await kit.call(name, { sessionId, ...args }));
        expect(reply, name).not.toContain(elsewhere);
        expect(reply, name).not.toContain('held.docx');
        expect(reply, name).not.toContain('historyRetained":true');
        expect(snapshot(elsewhere), name).toEqual(before);
      }
      await host.close();
      rmSync(elsewhere, { recursive: true, force: true });
    });
  }
});
