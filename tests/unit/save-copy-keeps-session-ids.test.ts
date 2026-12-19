// Saving a copy, or a save that is refused, must leave the open session in a state its listed ids still name.
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import AdmZip from 'adm-zip';
import { DocxParser } from '../../packages/engine/src/index';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { LEAN6_HANDLERS } from '../../packages/engine/src/tool-layer/lib/mcp-tool-adapter';

let dir: string;
let file: string;

beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-copy-ids-'));
  file = path.join(dir, 'in.docx');
  const zip = new AdmZip(DocxParser.createNewDocument('blank').rezip());
  const xml = zip.readAsText('word/document.xml');
  const p = (text: string) => `<w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="11111111"><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const at = xml.indexOf('<w:body>') + 8;
  zip.updateFile('word/document.xml', Buffer.from(xml.slice(0, at) + p('first words') + p('second words') + xml.slice(xml.lastIndexOf('<w:sectPr'))));
  fs.writeFileSync(file, zip.toBuffer());
});

afterEach(() => fs.rmSync(dir, { recursive: true, force: true }));

type Reply = Record<string, unknown> & { ok?: boolean; toonText?: string; message?: string };

describe('save_document with a copy of a file with repeated ids', () => {
  it('leaves ids that the session lists and takes', async () => {
    const store = createMcpSessionStore({ allowedDirs: [dir] } as never);
    const call = (name: string, args: Record<string, unknown>) => (LEAN6_HANDLERS as never as Record<string, (s: unknown, a: unknown) => Promise<Reply>>)[name]!(store, args);
    const opened = await call('open_document', { path: file });
    const sessionId = opened['sessionId'] as string;
    const rows = async () => String((await call('inspect_document', { sessionId })).toonText).split('\n').filter((line) => line.includes('words')).map((line) => line.split(' | ')[0]!.trim());
    const before = await rows();
    const saved = await call('save_document', { sessionId, outPath: path.join(dir, 'copy.docx'), copy: true });
    expect(saved.ok, JSON.stringify(saved).slice(0, 300)).toBe(true);
    const after = await rows();
    const edited = await call('execute_batch', { sessionId, operations: [{ action: 'replace', target: after[1], text: 'changed second' }] });
    expect(edited.ok, JSON.stringify({ before, after, edited }).slice(0, 500)).toBe(true);
    const text = String((await call('inspect_document', { sessionId })).toonText);
    expect(text).toContain('first words');
    expect(text).toContain('changed second');
  });
});
