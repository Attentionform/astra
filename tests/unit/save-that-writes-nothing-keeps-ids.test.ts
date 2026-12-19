// A copy, or a save that writes nothing, leaves the open document as it was: repeated paragraph ids and the title.
import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import AdmZip from 'adm-zip';
import { Document, DocxParser } from '../../packages/engine/src/index';
import { getDuplicateParaIdPolicy, setDuplicateParaIdPolicy } from '../../packages/engine/src/parser';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { LEAN6_HANDLERS } from '../../packages/engine/src/tool-layer/lib/mcp-tool-adapter';

// As the server runs: it renumbers repeated ids on a write unless it is strict.
const policy = getDuplicateParaIdPolicy();
beforeAll(() => setDuplicateParaIdPolicy('renumber'));
afterAll(() => setDuplicateParaIdPolicy(policy));

let dir: string;
let file: string;
beforeEach(async () => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-twins-'));
  file = path.join(dir, 'in.docx');
  const zip = new AdmZip(await (await Document.create({ template: 'report', markdown: '# Head\n\nText.\n' } as never)).toBuffer());
  const xml = zip.readAsText('word/document.xml');
  const twin = (text: string) => `<w:p w14:paraId="11111111"><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const at = xml.lastIndexOf('<w:sectPr');
  const core = zip.readAsText('docProps/core.xml');
  const titled = core.includes('<dc:title') ? core.replace(/<dc:title[^>]*?(\/>|>[\s\S]*?<\/dc:title>)/, '<dc:title>Report</dc:title>') : core.replace('</cp:coreProperties>', '<dc:title>Report</dc:title></cp:coreProperties>');
  zip.updateFile('docProps/core.xml', Buffer.from(titled));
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
      title: h.ast.metadata?.title,
      core: h.parser.getZipAdapter().readBuffer!('docProps/core.xml')?.toString(),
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

const setBranchMode = (mode: number) => {
  const heads = path.join(dir, '.astra', 'in.docx', '.git', 'refs', 'heads');
  if (fs.existsSync(heads)) for (const branch of fs.readdirSync(heads)) fs.chmodSync(path.join(heads, branch), mode);
};

type Kind = {
  /** Arranges the failure, and gives the save arguments. */
  arrange: (sessionId: string) => Record<string, unknown>;
  saves: boolean;
};
const blocked = () => {
  // A folder where the file should go: the write fails.
  fs.mkdirSync(path.join(dir, 'first.docx'));
  return path.join(dir, 'first.docx');
};
const KINDS: Record<string, Kind> = {
  'a saved copy': { arrange: () => ({ outPath: path.join(dir, 'first.docx'), copy: true }), saves: true },
  'a refused save': { arrange: () => (refuseOnce(), { outPath: path.join(dir, 'first.docx') }), saves: false },
  'a copy that cannot be written': { arrange: () => ({ outPath: blocked(), copy: true }), saves: false },
  'a save that cannot be written': { arrange: () => ({ outPath: blocked() }), saves: false },
  'a save while the history is locked': {
    arrange: () => {
      const repo = path.join(dir, '.astra', 'first.docx');
      fs.mkdirSync(repo, { recursive: true });
      fs.writeFileSync(path.join(repo, '.astra-init.lock'), JSON.stringify({ version: 1, pid: 999999, token: 'interrupted' }));
      return { outPath: path.join(dir, 'first.docx') };
    },
    saves: false,
  },
  'a save whose history commit fails': {
    arrange: () => {
      // The history of the opened file exists. A read-only branch makes its next commit fail.
      setBranchMode(0o400);
      return {};
    },
    saves: false,
  },
};

describe.each(Object.keys(KINDS))('%s of a document with repeated ids', (name) => {
  const kind = KINDS[name]!;
  it('leaves the open document as it was, and the next save renumbers and lists the ids', async () => {
    const { call, sessionId, ids } = await open();
    const before = await ids();
    const args = kind.arrange(sessionId);
    const first = await call('save_document', { sessionId, ...args });
    expect(first.ok, JSON.stringify(first)).toBe(kind.saves);
    setBranchMode(0o644);
    if (name === 'a saved copy') {
      expect(new Set(written('first.docx')).size).toBe(2);
      expect(first['title']).toBe('Head');
    }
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
