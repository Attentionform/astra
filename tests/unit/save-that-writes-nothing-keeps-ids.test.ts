// A copy, or a refused save, does not renumber repeated paragraph ids in the open document.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import AdmZip from 'adm-zip';
import { Document, DocxParser } from '../../packages/engine/src/index';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { LEAN6_HANDLERS } from '../../packages/engine/src/tool-layer/lib/mcp-tool-adapter';

let dir: string;
let file: string;
beforeEach(async () => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-twins-'));
  file = path.join(dir, 'in.docx');
  const zip = new AdmZip(await (await Document.create({ template: 'report', markdown: '# Head\n\nText.\n' } as never)).toBuffer());
  const xml = zip.readAsText('word/document.xml');
  const twin = (text: string) => `<w:p w14:paraId="11111111"><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const at = xml.lastIndexOf('<w:sectPr');
  zip.updateFile('word/document.xml', Buffer.from(xml.slice(0, at) + twin('one') + twin('two') + xml.slice(at)));
  fs.writeFileSync(file, zip.toBuffer());
});
afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(dir, { recursive: true, force: true });
});

type Reply = Record<string, unknown> & { ok?: boolean };
const open = async () => {
  const store = createMcpSessionStore({ allowedDirs: [dir] } as never);
  const call = (name: string, args: Record<string, unknown>) => (LEAN6_HANDLERS as never as Record<string, (s: unknown, a: unknown) => Promise<Reply>>)[name]!(store, args);
  const sessionId = (await call('open_document', { path: file }))['sessionId'] as string;
  const ids = () =>
    store.withSession(sessionId, async (h) => ({
      listed: h.ast.sections.flatMap((s) => s.nodes).map((n) => n.id),
      xml: [...h.parser.readDocumentXml().matchAll(/w14:paraId="([0-9A-F]{8})"/g)].map((m) => m[1]),
    }));
  return { call, sessionId, ids };
};
/** The ids of the two twin paragraphs in a written file. */
const written = (name: string): string[] =>
  [...new AdmZip(path.join(dir, name)).readAsText('word/document.xml').matchAll(/w14:paraId="([0-9A-F]{8})"/g)].map((m) => m[1]!).slice(-2);

const refuseOnce = () => {
  const build = DocxParser.prototype.buildChecked;
  vi.spyOn(DocxParser.prototype, 'buildChecked').mockImplementationOnce(async function (this: DocxParser, options) {
    const real = await build.call(this, options);
    return { ...real, validation: { ok: false, errors: [{ description: 'made up', xPath: '/w:document' }] } as never };
  });
};

describe.each(['a saved copy', 'a refused save'] as const)('%s of a document with repeated ids', (kind) => {
  it('leaves the ids of the open document, and the next save renumbers and lists them', async () => {
    const { call, sessionId, ids } = await open();
    const before = await ids();
    if (kind === 'a refused save') refuseOnce();
    const first = await call('save_document', { sessionId, outPath: path.join(dir, 'first.docx'), ...(kind === 'a saved copy' ? { copy: true } : {}) });
    expect(first.ok).toBe(kind === 'a saved copy');
    if (kind === 'a saved copy') expect(new Set(written('first.docx')).size).toBe(2);
    expect(await ids()).toEqual(before);
    // The listed ids still address their blocks.
    expect((await call('execute_batch', { sessionId, operations: [{ action: 'replace', target: before.listed.at(-1), text: 'changed' }] })).ok).toBe(true);

    expect((await call('save_document', { sessionId, outPath: path.join(dir, 'final.docx') })).ok).toBe(true);
    const after = await ids();
    expect(after.listed.slice(-2)).toEqual(written('final.docx'));
    expect(after.xml.slice(-2)).toEqual(written('final.docx'));
    // The edit made through a listed id is in the file, in the second of the two paragraphs.
    expect(new AdmZip(path.join(dir, 'final.docx')).readAsText('word/document.xml')).toMatch(/>one<\/w:t>[\s\S]*>changed<\/w:t>/);
  });
});
