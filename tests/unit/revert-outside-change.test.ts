/** A revert never drops content that another program wrote and history does not hold, also when the file was opened again since. */
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { toolTable } from '../../packages/engine/src/tool-layer/tool-table';
import { DocxParser } from '../../packages/engine/src/parser';
import AdmZip from 'adm-zip';

let dir: string;
let file: string;
let before: string | undefined;
const tools = toolTable();
type Result = Record<string, unknown>;

beforeEach(() => {
  dir = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'astra-revert-')));
  file = path.join(dir, 'a.docx');
  before = process.env.ASTRA_EXTRA_DOC_ROOTS;
  process.env.ASTRA_EXTRA_DOC_ROOTS = dir;
});

afterEach(() => {
  if (before === undefined) delete process.env.ASTRA_EXTRA_DOC_ROOTS;
  else process.env.ASTRA_EXTRA_DOC_ROOTS = before;
  fs.rmSync(dir, { recursive: true, force: true });
});

const withText = (text: string): Buffer => {
  const zip = new AdmZip(DocxParser.createNewDocument('blank').rezip());
  zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace('<w:body>', `<w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p>`)));
  return zip.toBuffer();
};
const textOfFile = (): string => new AdmZip(file).readAsText('word/document.xml');

/** A file with two saved versions, then written by another program, then opened again. */
const changedOutside = async () => {
  fs.writeFileSync(file, withText('first'));
  const store = createMcpSessionStore();
  const call = async (name: string, args: Result) => (await tools[name]!.handler(store, args)) as Result;
  const opened = await call('open_document', { path: file });
  await call('execute_batch', { sessionId: opened['sessionId'], operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'second' }] });
  await call('save_document', { sessionId: opened['sessionId'] });
  await call('close_document', { sessionId: opened['sessionId'] });
  fs.writeFileSync(file, withText('WRITTEN ELSEWHERE'));
  const again = await call('open_document', { path: file });
  return { call, sessionId: again['sessionId'] };
};

describe('after another program changed the file', () => {
  it('a revert of the newly opened document is refused, and the content stays', async () => {
    const { call, sessionId } = await changedOutside();
    const result = await call('revert_document', { sessionId, steps: 1 });
    expect(result).toMatchObject({ ok: false, code: 'E_CONFLICT' });
    expect(textOfFile()).toContain('WRITTEN ELSEWHERE');
  });

  it('with overwrite, the content is recorded before it is replaced', async () => {
    const { call, sessionId } = await changedOutside();
    expect(await call('revert_document', { sessionId, steps: 1, overwrite: true })).toMatchObject({ ok: true });
    expect(textOfFile()).not.toContain('WRITTEN ELSEWHERE');
    const history = (await call('get_document_history', { sessionId })) as { commits?: Array<{ message: string }> };
    expect(JSON.stringify(history)).toContain('as it was before it was replaced');
  });

  it('a revert of a document that nothing else wrote still works, also after it was opened again', async () => {
    fs.writeFileSync(file, withText('first'));
    const store = createMcpSessionStore();
    const call = async (name: string, args: Result) => (await tools[name]!.handler(store, args)) as Result;
    const opened = await call('open_document', { path: file });
    await call('execute_batch', { sessionId: opened['sessionId'], operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'second' }] });
    await call('save_document', { sessionId: opened['sessionId'] });
    await call('close_document', { sessionId: opened['sessionId'] });
    const again = await call('open_document', { path: file });
    expect(await call('revert_document', { sessionId: again['sessionId'], steps: 1 })).toMatchObject({ ok: true });
    expect(await call('redo_document', { sessionId: again['sessionId'] })).toMatchObject({ ok: true });
    expect(textOfFile()).toContain('second');
  });
});
