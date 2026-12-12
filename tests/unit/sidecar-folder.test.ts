/**
 * No clutter beside a person's documents (UX-18): everything ASTra keeps is inside `.astra/`, which the person's own git ignores; page previews of a toolkit
 * go when the document is closed; `astra history --where` says where a history is.
 */
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { DocxParser } from '@attentionform/astra-engine';
import { ensureAstraGitRepo, getRepoDir, getSidecarHistoryWarning, initAstraRepo } from '../../packages/engine/src/git';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { run } from '../../packages/cli/src/cli';

const rendered = vi.hoisted(() => ({ outDir: '' }));
vi.mock('@attentionform/astra-engine', async (original) => ({
  ...(await original<typeof import('@attentionform/astra-engine')>()),
  renderDocxToImages: async () => {
    const image = `${rendered.outDir}/page-1.png`;
    fs.mkdirSync(rendered.outDir, { recursive: true });
    fs.writeFileSync(image, 'png');
    return { images: [{ page: 1, path: image, bytes: 3, format: 'png' }], totalPages: 1, outDir: rendered.outDir };
  },
}));

let dir: string;
let out: string[];
beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-side-'));
  out = [];
  vi.spyOn(console, 'log').mockImplementation((...a: unknown[]) => { out.push(a.join(' ')); });
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  vi.spyOn(process.stdout, 'write').mockImplementation((chunk: unknown) => { out.push(String(chunk)); return true; });
  vi.spyOn(process.stderr, 'write').mockImplementation(() => true);
});
afterEach(() => { vi.restoreAllMocks(); fs.rmSync(dir, { recursive: true, force: true }); });

const doc = (): string => {
  const file = path.join(dir, 'a.docx');
  fs.writeFileSync(file, DocxParser.createNewDocument('blank').rezip());
  return file;
};

/** A history with its first version, as `history --init` makes one; the second call is what any later open does. */
async function startHistory(file: string): Promise<void> {
  await initAstraRepo(file, new DocxParser(fs.readFileSync(file)).readDocumentXml());
  await ensureAstraGitRepo(file);
}

describe('what ASTra keeps beside a document', () => {
  it('is all inside .astra, which git ignores', async () => {
    const file = doc();
    await startHistory(file);
    expect(fs.readdirSync(dir).sort()).toEqual(['.astra', 'a.docx']);
    expect(fs.readFileSync(path.join(dir, '.astra', '.gitignore'), 'utf8')).toBe('*\n');
    expect(fs.existsSync(path.join(dir, '.astra', '.astra-tombstones.json'))).toBe(true);
  });

  it('keeps a .gitignore that a person wrote', async () => {
    const file = doc();
    fs.mkdirSync(path.join(dir, '.astra'));
    fs.writeFileSync(path.join(dir, '.astra', '.gitignore'), '!keep\n');
    await ensureAstraGitRepo(file);
    expect(fs.readFileSync(path.join(dir, '.astra', '.gitignore'), 'utf8')).toBe('!keep\n');
  });

  it('still notices that the history of a document was deleted', async () => {
    const file = doc();
    await startHistory(file);
    fs.rmSync(getRepoDir(file), { recursive: true, force: true });
    await ensureAstraGitRepo(file);
    expect(getSidecarHistoryWarning(file)).toMatch(/history/i);
  });
});

describe('page previews of a session', () => {
  async function sessionWithPreview(): Promise<{ store: ReturnType<typeof createMcpSessionStore>; id: string; preview: string }> {
    const store = createMcpSessionStore();
    const handle = await store.openBuffer(DocxParser.createNewDocument('blank').rezip(), 'a.docx');
    const pages = path.join(dir, '.astra', 'pages');
    fs.mkdirSync(pages, { recursive: true });
    const preview = path.join(pages, 'a-page-1.png');
    fs.writeFileSync(preview, 'x');
    store.get(handle.sessionId).previewFiles = new Set([preview]);
    return { store, id: handle.sessionId, preview };
  }

  it('go when the document is closed', async () => {
    const { store, id, preview } = await sessionWithPreview();
    await store.closeDocument(id);
    expect(fs.existsSync(preview)).toBe(false);
  });

  it('go when every session is closed', async () => {
    const { store, preview } = await sessionWithPreview();
    store.clear();
    expect(fs.existsSync(preview)).toBe(false);
  });
});

describe('astra visual', () => {
  it('leaves only the file named by --out', async () => {
    const file = doc();
    rendered.outDir = path.join(dir, 'render-run');
    expect(await run(['visual', file, '--out', path.join(dir, 'p.png')])).toBe(0);
    expect(fs.readFileSync(path.join(dir, 'p.png'), 'utf8')).toBe('png');
    expect(fs.existsSync(rendered.outDir)).toBe(false);
  });
});

describe('astra history --where', () => {
  it('prints the folder, with and without a history', async () => {
    const file = doc();
    expect(await run(['history', file, '--where'])).toBe(0);
    expect(out.join('\n')).toContain(path.join(dir, '.astra', 'a.docx'));
    expect(out.join('\n')).toMatch(/no history yet/i);
    out.length = 0;
    expect(await run(['history', file, '--init'])).toBe(0);
    out.length = 0;
    expect(await run(['history', file, '--where'])).toBe(0);
    expect(out.join('\n')).toContain(path.join(dir, '.astra', 'a.docx'));
    expect(out.join('\n')).not.toMatch(/no history yet/i);
  });
});
