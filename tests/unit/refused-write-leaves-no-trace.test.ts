// A write that is refused leaves the file, its backup and the open session as they were.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import AdmZip from 'adm-zip';
import { run } from '../../packages/cli/src/cli';
import { Document } from '../../packages/engine/src/index';
import { getRepoDir } from '../../packages/engine/src/git';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { LEAN6_HANDLERS } from '../../packages/engine/src/tool-layer/lib/mcp-tool-adapter';

let dir: string;

beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-refused-'));
  vi.spyOn(console, 'log').mockImplementation(() => undefined);
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
});

afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(dir, { recursive: true, force: true });
});

describe('a stream flush that the history refuses', () => {
  it('leaves no backup', async () => {
    const file = path.join(dir, 'in.docx');
    fs.writeFileSync(file, await (await Document.create({ markdown: 'Text.\n' })).toBuffer());
    expect(await run(['history', file, '--init'])).toBe(0);
    const before = fs.readFileSync(file);
    fs.writeFileSync(path.join(getRepoDir(file), '.astra-init.lock'), JSON.stringify({ version: 2, pid: 999999, hostname: 'other-host', token: 'held' }));
    const lines = path.join(dir, 'lines.jsonl');
    fs.writeFileSync(lines, `${JSON.stringify({ operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'x' }] })}\n`);
    expect(await run(['batch', file, lines, '--stream', '--backup'])).not.toBe(0);
    expect(fs.readFileSync(file).equals(before)).toBe(true);
    expect(fs.readdirSync(dir).filter((name) => name.includes('.bak'))).toEqual([]);
  });
});

type Reply = Record<string, unknown> & { ok?: boolean };

describe('a strict save_document that is refused', () => {
  it('leaves the title of the open session as it was', async () => {
    const file = path.join(dir, 'in.docx');
    const doc = await Document.create({ template: 'report', markdown: '# Probe heading\n\nText.\n' } as never);
    const zip = new AdmZip(await doc.toBuffer());
    const xml = zip.readAsText('word/document.xml');
    const twin = '<w:p w14:paraId="11111111"><w:r><w:t>twin</w:t></w:r></w:p>';
    const at = xml.lastIndexOf('<w:sectPr');
    zip.updateFile('word/document.xml', Buffer.from(xml.slice(0, at) + twin + twin + xml.slice(at)));
    const core = zip.readAsText('docProps/core.xml');
    zip.updateFile('docProps/core.xml', Buffer.from(core.replace(/<dc:title>[^<]*<\/dc:title>|<dc:title\/>/, '<dc:title>Report</dc:title>')));
    fs.writeFileSync(file, zip.toBuffer());

    const store = createMcpSessionStore({ allowedDirs: [dir] } as never);
    const call = (name: string, args: Record<string, unknown>) => (LEAN6_HANDLERS as never as Record<string, (s: unknown, a: unknown) => Promise<Reply>>)[name]!(store, args);
    const sessionId = (await call('open_document', { path: file }))['sessionId'] as string;
    const handle = (store as never as { get?: (id: string) => unknown }).get;
    const titleNow = async () => store.withSession(sessionId, async (h) => ({ meta: h.ast.metadata?.title, core: h.parser.getZipAdapter().readText('docProps/core.xml') }));
    void handle;
    const before = await titleNow();
    const saved = await call('save_document', { sessionId, outPath: path.join(dir, 'out.docx'), strict: true });
    expect(saved.ok).toBe(false);
    expect(fs.existsSync(path.join(dir, 'out.docx'))).toBe(false);
    expect(await titleNow()).toEqual(before);
  });
});
