// A write that is refused leaves the file, its backup and the open session as they were.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import AdmZip from 'adm-zip';
import { run } from '../../packages/cli/src/cli';
import { Document, DocxParser } from '../../packages/engine/src/index';
import { getRepoDir } from '../../packages/engine/src/git';
import { runWithStdin } from '../helpers/cli-stdin';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { LEAN6_HANDLERS } from '../../packages/engine/src/tool-layer/lib/mcp-tool-adapter';

let dir: string;
const LINE = `${JSON.stringify({ operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'x' }] })}\n`;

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
    // 1 is a refused operation or write; 2 would be a command the CLI did not understand.
    const written: string[] = [];
    for (const stream of [process.stdout, process.stderr]) vi.spyOn(stream, 'write').mockImplementation(((chunk: unknown) => (written.push(String(chunk)), true)) as never);
    expect(await runWithStdin(['batch', file, '-', '--stream', '--backup'], LINE)).toBe(1);
    expect(fs.readFileSync(file).equals(before)).toBe(true);
    expect(fs.readdirSync(dir).filter((name) => name.includes('.bak'))).toEqual([]);
    // The reply names the lock and says what to do about it, not something about the output path.
    const said = [...vi.mocked(console.log).mock.calls, ...vi.mocked(console.error).mock.calls].join(' ') + written.join(' ');
    expect(said).toContain('owner pid 999999');
    expect(said).toContain('Do not delete the lock');
    expect(said).not.toContain('output path is writable');
  });

  it('leaves no backup when the lock appears while the flush builds the file', async () => {
    const file = path.join(dir, 'in.docx');
    fs.writeFileSync(file, await (await Document.create({ markdown: 'Text.\n' })).toBuffer());
    expect(await run(['history', file, '--init'])).toBe(0);
    const before = fs.readFileSync(file);
    // The first build is the one the validator checks, the second is the one that would be written.
    const build = DocxParser.prototype.rezip;
    let builds = 0;
    vi.spyOn(DocxParser.prototype, 'rezip').mockImplementation(function (this: DocxParser, options) {
      if (++builds === 2) fs.writeFileSync(path.join(getRepoDir(file), '.astra-init.lock'), JSON.stringify({ version: 2, pid: 999999, hostname: 'other-host', token: 'held' }));
      return build.call(this, options);
    });
    // 1 is a refused operation or write; 2 would be a command the CLI did not understand.
    expect(await runWithStdin(['batch', file, '-', '--stream', '--backup'], LINE)).toBe(1);
    expect(builds).toBeGreaterThanOrEqual(2);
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
