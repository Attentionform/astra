// The MCP server renumbers repeated paragraph ids when it writes. No call may leave the open document listing ids
// that its own XML no longer has: either the XML still repeats the ids, or the listed ids are the XML's ids.
import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, it } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { getDuplicateParaIdPolicy, setDuplicateParaIdPolicy } from '../../packages/engine/src/parser';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { handleOpenDocument } from '../../packages/engine/src/tool-layer/lib/mcp/handlers/open-inspect';
import { handleExecuteBatch } from '../../packages/engine/src/tool-layer/lib/mcp/handlers/search-batch';
import { handleSaveDocument } from '../../packages/engine/src/tool-layer/lib/mcp/handlers/save-close';
import { handleRevertDocument, handleRedoDocument } from '../../packages/engine/src/tool-layer/lib/mcp/handlers/history';
import { handleValidateDocument, handleSanitizeDocument } from '../../packages/engine/src/tool-layer/lib/mcp/handlers/parity';
import { handleComposeDocument } from '../../packages/engine/src/tool-layer/tools/compose-document';

// The server sets this when it starts, unless it is strict.
const before = getDuplicateParaIdPolicy();
beforeAll(() => setDuplicateParaIdPolicy('renumber'));
afterAll(() => setDuplicateParaIdPolicy(before));

let dir: string;
let file: string;
beforeEach(async () => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-ids-'));
  file = path.join(dir, 'in.docx');
  const zip = new AdmZip(await (await Document.create({ template: 'report', markdown: '# Head\n\nText.\n' } as never)).toBuffer());
  const xml = zip.readAsText('word/document.xml');
  const twin = (text: string) => `<w:p w14:paraId="11111111"><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const at = xml.lastIndexOf('<w:sectPr');
  zip.updateFile('word/document.xml', Buffer.from(xml.slice(0, at) + twin('one') + twin('two') + xml.slice(at)));
  fs.writeFileSync(file, zip.toBuffer());
});
afterEach(() => fs.rmSync(dir, { recursive: true, force: true }));

type Handler = (store: never, args: never) => Promise<{ ok?: boolean }>;
const open = async () => {
  const store = createMcpSessionStore({ allowedDirs: [dir] } as never);
  const call = (handler: unknown, args: Record<string, unknown>) => (handler as Handler)(store as never, args as never);
  const opened = await call(handleOpenDocument, { path: file });
  const sessionId = (opened as unknown as { sessionId: string }).sessionId;
  const twins = () =>
    store.withSession(sessionId, async (h) => {
      const blocks = h.ast.sections.flatMap((s) => s.nodes);
      const listed = blocks.filter((n) => /^(one|two|changed)$/.test(String(n.metadata?.text ?? ''))).map((n) => n.id);
      const xml = [...h.parser.readDocumentXml().matchAll(/<w:p [^>]*w14:paraId="([0-9A-F]{8})"[^>]*>(?:(?!<\/w:p>).)*?<w:t[^>]*>(?:one|two|changed)</g)].map((m) => m[1]);
      return { listed, xml };
    });
  const agree = async (after: string) => {
    const { listed, xml } = await twins();
    expect(xml, after).toHaveLength(2);
    if (xml[0] !== xml[1]) expect(listed, after).toEqual(xml);
  };
  const edit = () => call(handleExecuteBatch, { sessionId, operations: [{ action: 'replace', target: '11111111_dup', text: 'changed' }] });
  const save = () => call(handleSaveDocument, { sessionId });
  return { call, sessionId, twins, agree, edit, save };
};
const written = () => [...new AdmZip(file).readAsText('word/document.xml').matchAll(/w14:paraId="([0-9A-F]{8})"/g)].map((m) => m[1]).slice(-2);

describe('the ids of an open document with repeated paragraph ids', () => {
  it('stay as listed through an edit, and are renumbered and listed by the save', async () => {
    const s = await open();
    expect((await s.edit()).ok).toBe(true);
    await s.agree('the edit');
    // Measuring the size after a write call changes nothing in the document.
    expect((await s.twins()).xml).toEqual(['11111111', '11111111']);
    expect((await s.save()).ok).toBe(true);
    await s.agree('the save');
    expect((await s.twins()).listed).toEqual(written());
    expect(new Set(written()).size).toBe(2);
  });

  it('leave a strict save refused after an edit, as before it', async () => {
    const s = await open();
    const strictSave = () => s.call(handleSaveDocument, { sessionId: s.sessionId, strict: true });
    const before = await strictSave().then((r) => r.ok, () => false);
    await s.edit();
    const after = await strictSave().then((r) => r.ok, () => false);
    expect([before, after]).toEqual([false, false]);
  });

  it.each([
    ['compose_document', handleComposeDocument, { markdown: 'More.' }],
    ['validate_document', handleValidateDocument, {}],
    ['sanitize_document', handleSanitizeDocument, {}],
  ] as const)('match the XML after %s', async (name, handler, args) => {
    const s = await open();
    const reply = await s.call(handler, { sessionId: s.sessionId, ...args });
    expect(reply.ok, JSON.stringify(reply)).toBe(true);
    await s.agree(name);
  });

  it('match the XML after a revert and a redo', async () => {
    const s = await open();
    await s.edit();
    await s.save();
    for (const [name, handler] of [['revert', handleRevertDocument], ['redo', handleRedoDocument]] as const) {
      const reply = await s.call(handler, { sessionId: s.sessionId });
      expect(reply.ok, JSON.stringify(reply)).toBe(true);
      await s.agree(name);
    }
  });
});
