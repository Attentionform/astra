// A file that something else changed after the session opened or wrote it is not overwritten unless the caller says so.
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { Document, DocumentManager, DocxParser } from '../../packages/engine/src/index';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { LEAN6_HANDLERS } from '../../packages/engine/src/tool-layer/lib/mcp-tool-adapter';
import { forgetReadFiles, readDocx, writeDocx } from '../../packages/cli/src/cli/io';
import { getRepoDir } from '../../packages/engine/src/git';
import { handleRedoDocument, handleRevertDocument } from '../../packages/engine/src/tool-layer/lib/mcp/handlers/history';

let dir: string;
let file: string;
let outside: Buffer;

type Reply = Record<string, unknown> & { ok?: boolean; code?: string; message?: string; remedy?: string; sessionId?: string };

beforeEach(async () => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-outside-'));
  file = path.join(dir, 'in.docx');
  fs.writeFileSync(file, DocxParser.createNewDocument('blank').rezip());
  const other = await Document.create();
  await other.addParagraph('written by another program');
  outside = await other.toBuffer();
  other.close();
});

afterEach(() => fs.rmSync(dir, { recursive: true, force: true }));

function session() {
  const store = createMcpSessionStore({ allowedDirs: [dir] } as never) as never;
  const handlers = { ...LEAN6_HANDLERS, revert_document: handleRevertDocument, redo_document: handleRedoDocument } as never as Record<string, (s: unknown, a: unknown) => Promise<Reply>>;
  const call = (name: string, args: Record<string, unknown>) => handlers[name]!(store, args);
  stores.set(call, store);
  return call;
}

const stores = new WeakMap<object, never>();
const storeOf = (call: object) => stores.get(call)!;

const handleHistoryExists = async (docx: string) => fs.existsSync(getRepoDir(docx));

async function textOf(docx: string) {
  const doc = await Document.open(docx);
  const text = await doc.toMarkdown();
  doc.close();
  return text;
}

const edit = (text: string) => [{ action: 'insert', type: 'paragraph', anchor: 'end', text }];

async function openEdited() {
  const call = session();
  const sessionId = (await call('open_document', { path: file })).sessionId as string;
  expect((await call('execute_batch', { sessionId, operations: edit('mine') })).ok).toBe(true);
  return { call, sessionId };
}

const onDisk = () => fs.readFileSync(file);

describe('save_document and a file changed outside', () => {
  it('refuses, writes nothing, and says how to go on', async () => {
    const { call, sessionId } = await openEdited();
    fs.writeFileSync(file, outside);
    const saved = await call('save_document', { sessionId });
    expect(saved.ok).toBe(false);
    expect(saved.code).toBe('E_CONFLICT');
    expect(saved.remedy).toMatch(/outPath/);
    expect(saved.remedy).toMatch(/overwrite: true/);
    expect(onDisk().equals(outside)).toBe(true);
    // The open document is still usable: its edit can go to another file.
    const elsewhere = path.join(dir, 'mine.docx');
    expect((await call('save_document', { sessionId, outPath: elsewhere })).ok).toBe(true);
    expect(onDisk().equals(outside)).toBe(true);
  });

  it('refuses when outPath names the open file itself', async () => {
    const { call, sessionId } = await openEdited();
    fs.writeFileSync(file, outside);
    expect((await call('save_document', { sessionId, outPath: file })).code).toBe('E_CONFLICT');
    expect(onDisk().equals(outside)).toBe(true);
  });

  it('overwrites when told to, and the next save needs no flag', async () => {
    const { call, sessionId } = await openEdited();
    fs.writeFileSync(file, outside);
    expect((await call('save_document', { sessionId, overwrite: true })).ok).toBe(true);
    expect(onDisk().equals(outside)).toBe(false);
    expect((await call('execute_batch', { sessionId, operations: edit('again') })).ok).toBe(true);
    expect((await call('save_document', { sessionId })).ok).toBe(true);
  });

  it('keeps what overwrite replaces as a version in the history', async () => {
    const { call, sessionId } = await openEdited();
    fs.writeFileSync(file, outside);
    expect((await call('save_document', { sessionId, overwrite: true })).ok).toBe(true);
    const reverted = await handleRevertDocument(storeOf(call), { sessionId, steps: 1 });
    expect(reverted.ok, JSON.stringify(reverted)).toBe(true);
    expect(await textOf(file)).toContain('written by another program');
  });

  it('still saves to another file when the open one has become a link out of the allowed folders', async () => {
    const { call, sessionId } = await openEdited();
    const away = fs.mkdtempSync(path.join(os.homedir(), '.astra-outside-test-'));
    try {
      fs.writeFileSync(path.join(away, 'away.docx'), outside);
      fs.rmSync(file);
      fs.symlinkSync(path.join(away, 'away.docx'), file);
      expect((await call('save_document', { sessionId, outPath: path.join(dir, 'mine.docx') })).ok).toBe(true);
      expect((await call('save_document', { sessionId, outPath: file })).ok).toBe(false);
      expect(fs.readFileSync(path.join(away, 'away.docx')).equals(outside)).toBe(true);
    } finally {
      fs.rmSync(away, { recursive: true, force: true });
    }
  });

  it('saves as usual when the file is unchanged, rewritten with the same bytes, or gone', async () => {
    const { call, sessionId } = await openEdited();
    fs.writeFileSync(file, onDisk());
    expect((await call('save_document', { sessionId })).ok).toBe(true);
    expect((await call('save_document', { sessionId })).ok).toBe(true);
    fs.rmSync(file);
    expect((await call('save_document', { sessionId })).ok).toBe(true);
  });
});

describe('revert_document and redo_document and a file changed outside', () => {
  async function saved() {
    const opened = await openEdited();
    expect((await opened.call('save_document', { sessionId: opened.sessionId })).ok).toBe(true);
    return opened;
  }

  it('revert refuses and writes nothing, and overwrite: true goes through', async () => {
    const { call, sessionId } = await saved();
    fs.writeFileSync(file, outside);
    const refused = await call('revert_document', { sessionId, steps: 1 });
    expect(refused.code).toBe('E_CONFLICT');
    expect(onDisk().equals(outside)).toBe(true);
    expect((await call('revert_document', { sessionId, steps: 1, overwrite: true })).ok).toBe(true);
    expect(onDisk().equals(outside)).toBe(false);
  });

  it('redo refuses and writes nothing, and keeps the redo', async () => {
    const { call, sessionId } = await saved();
    expect((await call('revert_document', { sessionId, steps: 1 })).ok).toBe(true);
    fs.writeFileSync(file, outside);
    expect((await call('redo_document', { sessionId })).code).toBe('E_CONFLICT');
    expect(onDisk().equals(outside)).toBe(true);
    expect((await call('redo_document', { sessionId, overwrite: true })).ok).toBe(true);
  });
});

describe('Document.save and a file changed outside', () => {
  it('refuses, keeps the file, and takes another path or overwrite', async () => {
    const doc = await Document.open(file);
    await doc.addParagraph('mine');
    fs.writeFileSync(file, outside);
    await expect(doc.save()).rejects.toMatchObject({ code: 'E_CONFLICT' });
    await expect(doc.save(file)).rejects.toMatchObject({ code: 'E_CONFLICT' });
    expect(onDisk().equals(outside)).toBe(true);
    await doc.save(undefined, { overwrite: true });
    expect(onDisk().equals(outside)).toBe(false);
    await doc.addParagraph('again');
    await doc.save();
    doc.close();
  });

  it('writes another existing file as before, and follows it afterwards', async () => {
    const second = path.join(dir, 'second.docx');
    fs.writeFileSync(second, outside);
    const doc = await Document.open(file);
    await doc.addParagraph('mine');
    await doc.save(second);
    fs.writeFileSync(second, outside);
    await expect(doc.save()).rejects.toMatchObject({ code: 'E_CONFLICT' });
    doc.close();
  });
});

describe('one file under two names', () => {
  it('is still refused', async () => {
    const link = path.join(dir, 'link.docx');
    fs.linkSync(file, link);
    const { call, sessionId } = await openEdited();
    fs.writeFileSync(file, outside);
    expect((await call('save_document', { sessionId, outPath: link })).code).toBe('E_CONFLICT');
    expect((await call('save_document', { sessionId, outPath: link, copy: true })).code).toBe('E_VALIDATION');
    expect(onDisk().equals(outside)).toBe(true);
  });
});

describe('Document.save with overwrite and history', () => {
  it('keeps the replaced file one version back', async () => {
    const doc = await Document.open(file, { history: true });
    await doc.addParagraph('mine');
    fs.writeFileSync(file, outside);
    await doc.save(undefined, { overwrite: true });
    await doc.revert({ steps: 1 });
    expect(await textOf(file)).toContain('written by another program');
    doc.close();
  });
});

describe('Document revert and redo, and a file changed outside', () => {
  it('refuses both unless overwrite is true', async () => {
    const doc = await Document.open(file, { history: true });
    await doc.addParagraph('mine');
    await doc.save();
    const mine = onDisk();
    fs.writeFileSync(file, outside);
    await expect(doc.revert({ steps: 1 })).rejects.toMatchObject({ code: 'E_CONFLICT' });
    expect(onDisk().equals(outside)).toBe(true);
    fs.writeFileSync(file, mine);
    await doc.revert({ steps: 1 });
    fs.writeFileSync(file, outside);
    await expect(doc.redo()).rejects.toMatchObject({ code: 'E_CONFLICT' });
    expect(onDisk().equals(outside)).toBe(true);
    await doc.redo({ overwrite: true });
    // What the redo replaced is one version back.
    await doc.revert({ steps: 1 });
    expect(await textOf(file)).toContain('written by another program');
    await doc.addParagraph('after');
    await doc.save();
    doc.close();
  });
});

describe('DocumentManager and a file changed outside', () => {
  async function managed() {
    const manager = new DocumentManager();
    await manager.openDocument(file);
    const parser = manager.getParser();
    const change = () => {
      manager.beginTransaction();
      parser.reloadDocumentXml(parser.readDocumentXml().replace('<w:body>', '<w:body><w:p><w:r><w:t>mine</w:t></w:r></w:p>'));
    };
    return { manager, change };
  }

  it('refuses every write to the open file and takes overwrite or another path', async () => {
    const { manager, change } = await managed();
    change();
    await manager.commitTransaction('one');
    fs.writeFileSync(file, outside);
    change();
    await expect(manager.commitTransaction('two')).rejects.toMatchObject({ code: 'E_CONFLICT' });
    await expect(manager.saveDocument()).rejects.toMatchObject({ code: 'E_CONFLICT' });
    await expect(manager.undoLastAction()).rejects.toMatchObject({ code: 'E_CONFLICT' });
    await expect(manager.applyTrackedChanges('accept')).rejects.toMatchObject({ code: 'E_CONFLICT' });
    expect(onDisk().equals(outside)).toBe(true);
    await manager.saveAsDocument(path.join(dir, 'elsewhere.docx'));
    expect(onDisk().equals(outside)).toBe(true);
  });

  it('refuses updateNode and redo too', async () => {
    const { manager, change } = await managed();
    change();
    await manager.commitTransaction('one');
    change();
    await manager.commitTransaction('two');
    expect((await manager.undoLastAction()).success).toBe(true);
    fs.writeFileSync(file, outside);
    await expect(manager.redoLastAction()).rejects.toMatchObject({ code: 'E_CONFLICT' });
    await expect(manager.updateNode('p_1', '<w:p/>')).rejects.toMatchObject({ code: 'E_CONFLICT' });
    expect(onDisk().equals(outside)).toBe(true);
    expect(manager.canRedo()).toBe(true);
  });

  it('records nothing for a file that a refused save would have replaced', async () => {
    const { manager } = await managed();
    const other = path.join(dir, 'bad-target.docx');
    fs.writeFileSync(other, outside);
    const parser = manager.getParser();
    parser.reloadDocumentXml(parser.readDocumentXml().replace('<w:body>', '<w:body><w:bogus/>'));
    await expect(manager.saveAsDocument(other, { overwrite: true })).rejects.toMatchObject({ code: 'E_VALIDATION' });
    expect(fs.readFileSync(other).equals(outside)).toBe(true);
    expect(await handleHistoryExists(other)).toBe(false);
  });

  it('saveDocument with overwrite replaces the file, and later writes go through', async () => {
    const { manager, change } = await managed();
    fs.writeFileSync(file, outside);
    await manager.saveDocument({ overwrite: true });
    expect(onDisk().equals(outside)).toBe(false);
    change();
    await manager.commitTransaction('one');
  });
});

describe('overwrite when the replaced file cannot be recorded', () => {
  afterEach(() => delete process.env.ASTRA_HISTORY_MAX_COMMITS);

  it('replaces nothing, through every way in', async () => {
    const { call, sessionId } = await openEdited();
    const doc = await Document.open(file, { history: true });
    await doc.addParagraph('mine');
    const manager = new DocumentManager();
    await manager.openDocument(file);
    fs.writeFileSync(file, outside);
    process.env.ASTRA_HISTORY_MAX_COMMITS = '1';
    expect((await call('save_document', { sessionId, overwrite: true })).ok).toBe(false);
    await expect(doc.save(undefined, { overwrite: true })).rejects.toBeDefined();
    await expect(manager.saveDocument({ overwrite: true })).rejects.toBeDefined();
    expect(onDisk().equals(outside)).toBe(true);
    doc.close();
  });
});

describe('a command whose file changes while it runs', () => {
  it('writes nothing', async () => {
    forgetReadFiles();
    const mine = await readDocx(file);
    fs.writeFileSync(file, outside);
    await expect(writeDocx(file, mine)).rejects.toMatchObject({ code: 'E_CONFLICT' });
    expect(onDisk().equals(outside)).toBe(true);
    await readDocx(file);
    await writeDocx(file, mine);
    await writeDocx(file, outside);
    forgetReadFiles();
  });
});
