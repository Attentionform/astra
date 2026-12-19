// One request that writes a file builds the final zip once: the schema check reads the bytes that are written.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import AdmZip from 'adm-zip';
import { run } from '../../packages/cli/src/cli';
import { Document, DocxParser } from '../../packages/engine/src/index';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { LEAN6_HANDLERS } from '../../packages/engine/src/tool-layer/lib/mcp-tool-adapter';
import { handleComposeDocument } from '../../packages/engine/src/tool-layer/tools/compose-document';

let dir: string;
let file: string;
const said: string[] = [];

beforeEach(async () => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-one-zip-'));
  file = path.join(dir, 'in.docx');
  fs.writeFileSync(file, await (await Document.create({ template: 'report', markdown: '# Head\n\nText.\n' } as never)).toBuffer());
  said.length = 0;
  for (const stream of [process.stdout, process.stderr]) vi.spyOn(stream, 'write').mockImplementation(((chunk: unknown) => (said.push(String(chunk)), true)) as never);
  vi.spyOn(console, 'log').mockImplementation(() => undefined);
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
});

afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(dir, { recursive: true, force: true });
});

/** Every zip that `work` builds, in order. */
const zips = async (work: () => Promise<unknown>): Promise<Buffer[]> => {
  const build = DocxParser.prototype.rezip;
  const built: Buffer[] = [];
  const spy = vi.spyOn(DocxParser.prototype, 'rezip').mockImplementation(function (this: DocxParser, ...args: Parameters<typeof build>) {
    const bytes = build.apply(this, args);
    built.push(bytes);
    return bytes;
  });
  await work();
  spy.mockRestore();
  return built;
};

const INSERT = [{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'Added' }];
const json = (name: string, value: unknown): string => {
  const target = path.join(dir, name);
  fs.writeFileSync(target, JSON.stringify(value));
  return target;
};

type Reply = Record<string, unknown> & { ok?: boolean };
const server = () => {
  const store = createMcpSessionStore({ allowedDirs: [dir] } as never);
  return (name: string, args: Record<string, unknown>) => (LEAN6_HANDLERS as never as Record<string, (s: unknown, a: unknown) => Promise<Reply>>)[name]!(store, args);
};

describe('the zips a write builds', () => {
  it('command line batch: one, and it is the file written', async () => {
    const out = path.join(dir, 'out.docx');
    const built = await zips(async () => expect(await run(['batch', file, json('ops.json', INSERT), '--out', out])).toBe(0));
    expect(built).toHaveLength(1);
    expect(built[0]!.equals(fs.readFileSync(out))).toBe(true);
  });

  it('command line batch without validation: one', async () => {
    const out = path.join(dir, 'out.docx');
    const built = await zips(async () => expect(await run(['batch', file, json('ops.json', INSERT), '--no-validate', '--out', out])).toBe(0));
    expect(built).toHaveLength(1);
    expect(built[0]!.equals(fs.readFileSync(out))).toBe(true);
  });

  // Compose builds one zip of its own to write the list definitions, so it builds two in all.
  it('command line compose: one after the composing, and it is the file written', async () => {
    const out = path.join(dir, 'out.docx');
    fs.writeFileSync(path.join(dir, 'in.md'), '# T\n\n- a\n- b\n');
    const built = await zips(async () => expect(await run(['compose', file, path.join(dir, 'in.md'), '--out', out])).toBe(0));
    expect(built).toHaveLength(2);
    expect(built[1]!.equals(fs.readFileSync(out))).toBe(true);
  });

  it('save_document: one, and it is the file written, also for a copy', async () => {
    const call = server();
    const sessionId = (await call('open_document', { path: file }))['sessionId'] as string;
    await call('execute_batch', { sessionId, operations: INSERT });
    for (const [name, more] of [['saved.docx', {}], ['copy.docx', { copy: true }]] as const) {
      const out = path.join(dir, name);
      const built = await zips(async () => expect((await call('save_document', { sessionId, outPath: out, ...more })).ok).toBe(true));
      expect(built, name).toHaveLength(1);
      expect(built[0]!.equals(fs.readFileSync(out)), name).toBe(true);
    }
  });

  it('compose_document: one after the composing', async () => {
    const store = createMcpSessionStore({ allowedDirs: [dir] } as never);
    const open = (LEAN6_HANDLERS as never as Record<string, (s: unknown, a: unknown) => Promise<Reply>>)['open_document']!;
    const sessionId = (await open(store, { path: file }))['sessionId'] as string;
    const built = await zips(async () => expect((await handleComposeDocument(store, { sessionId, markdown: '# T\n\n- a\n- b\n' })).ok).toBe(true));
    expect(built).toHaveLength(2);
  });

  // The session carries on after a save: what it holds is what the file holds.
  it('save_document with repeated paragraph ids: one, and the session matches the file', async () => {
    const zip = new AdmZip(fs.readFileSync(file));
    const xml = zip.readAsText('word/document.xml');
    const twin = '<w:p w14:paraId="11111111"><w:r><w:t>twin</w:t></w:r></w:p>';
    const at = xml.lastIndexOf('<w:sectPr');
    zip.updateFile('word/document.xml', Buffer.from(xml.slice(0, at) + twin + twin + xml.slice(at)));
    fs.writeFileSync(file, zip.toBuffer());
    const store = createMcpSessionStore({ allowedDirs: [dir] } as never);
    const call = (name: string, args: Record<string, unknown>) => (LEAN6_HANDLERS as never as Record<string, (s: unknown, a: unknown) => Promise<Reply>>)[name]!(store, args);
    const sessionId = (await call('open_document', { path: file }))['sessionId'] as string;
    const out = path.join(dir, 'out.docx');
    const built = await zips(async () => expect((await call('save_document', { sessionId, outPath: out })).ok).toBe(true));
    expect(built).toHaveLength(1);
    expect(built[0]!.equals(fs.readFileSync(out))).toBe(true);
    const inSession = await store.withSession(sessionId, async (h) => h.parser.readDocumentXml());
    expect(inSession).toBe(new AdmZip(out).readAsText('word/document.xml'));
  });
});
