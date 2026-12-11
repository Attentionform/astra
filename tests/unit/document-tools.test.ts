/**
 * The tools of the MCP server as methods of `Document` (blind evaluation ISS-27): history, preview, revert, redo, the exact original, visual inspection,
 * the import of a file and describe. A method runs the handler of its tool, so it answers as the tool does.
 */
import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { mkdtempSync, rmSync, writeFileSync, existsSync, readFileSync, readdirSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createBlankDocxBuffer } from '@attentionform/astra-engine';
import { Document, AstraError } from '../../packages/engine/src/index';

let dir: string;
beforeAll(() => { dir = mkdtempSync(join(tmpdir(), 'astra-doc-tools-')); });
afterAll(() => { rmSync(dir, { recursive: true, force: true }); });

describe('Document has a method for every tool that it lacked', () => {
  it('history, preview, revert, redo and the original, on a file that came from outside ASTra', async () => {
    const file = join(dir, 'job.docx');
    const original = createBlankDocxBuffer('blank');
    writeFileSync(file, original);
    const doc = await Document.open(file, { history: true });
    await doc.compose('# Plan\n\nFirst version.\n');
    await doc.save();
    const hit = (await doc.search('First version')).hits[0];
    await doc.replace(hit.nodeId ?? (hit as unknown as { id: string }).id, 'Second version.');
    await doc.save();

    const history = await doc.history();
    expect(history.totalCommits).toBeGreaterThanOrEqual(2);
    expect(await doc.previewRevert({ steps: 1 })).toBeTruthy();
    await doc.revert({ steps: 1 });
    expect(await doc.toMarkdown()).toContain('First version');
    await doc.redo();
    expect(await doc.toMarkdown()).toContain('Second version');
    // The host's folder is not a model's: a path anywhere is the program's own choice.
    const elsewhere = mkdtempSync(join(tmpdir(), 'astra-doc-tools-out-'));
    try {
      await doc.exportOriginal(join(elsewhere, 'original.docx'));
      expect(existsSync(join(elsewhere, 'original.docx'))).toBe(true);
      expect(readFileSync(join(elsewhere, 'original.docx')).equals(original)).toBe(true);
    } finally {
      rmSync(elsewhere, { recursive: true, force: true });
    }
    await doc.close();
  });

  it('a failure is an AstraError with the code and remedy of the tool', async () => {
    const doc = await Document.create({ markdown: 'Text\n' });
    // A document that was never saved has no history: the answer is an empty list, as the tool says.
    expect(await doc.history()).toMatchObject({ totalCommits: 0, history: [] });
    await expect(doc.revert({ steps: 1 })).rejects.toBeInstanceOf(AstraError);
    await expect(doc.exportOriginal(join(dir, 'x.docx'), { overwrite: 'yes' as unknown as boolean })).rejects.toMatchObject({ code: 'E_VALIDATION' });
    await doc.close();
  });

  it('importFile reads a Markdown file into the document, and a state of the host is seen by the tool', async () => {
    writeFileSync(join(dir, 'notes.md'), '## From a file\n\nImported text.\n');
    const doc = await Document.create({ markdown: 'Start\n' });
    await doc.importFile(join(dir, 'notes.md'));
    expect(await doc.toMarkdown()).toContain('Imported text');
    expect(doc.isDirty).toBe(true);
    await doc.close();
  });

  it('export runs the export tool with all its options', async () => {
    const doc = await Document.create({ markdown: '# Title\n\nBody text.\n' });
    const inline = await doc.export({ format: 'markdown' });
    expect(String(inline.content)).toContain('Body text');
    const out = join(dir, 'exported.html');
    const written = await doc.export({ format: 'html', outPath: out });
    expect(existsSync(out)).toBe(true);
    expect(written.format).toBe('html');
    await expect(doc.export({ format: 'markdown', imageMode: 'file' })).rejects.toBeInstanceOf(AstraError);
    await doc.close();
  });

  it('visualInspect gives the layout of the live document, and describeOperation the fields of an action', async () => {
    const doc = await Document.create({ markdown: '# Title\n\nBody.\n' });
    const seen = await doc.visualInspect({ withVisual: false });
    expect(seen.telemetry).toBeTruthy();
    expect(Document.describeOperation('replace')).toMatchObject({ ok: true, action: 'replace' });
    await doc.close();
  });
});

// Every tool of the MCP server has a method of Document (a static one for the tools that make or open a document), so the SDK is as complete as the
// tools. A new tool fails this test until it has one.
const TOOL_METHODS: Record<string, { static?: true; name: string }> = {
  open_document: { static: true, name: 'open' },
  new_document: { static: true, name: 'create' },
  inspect_document: { name: 'inspect' },
  search_content: { name: 'search' },
  execute_batch: { name: 'batch' },
  save_document: { name: 'save' },
  close_document: { name: 'close' },
  compose_document: { name: 'compose' },
  export_document: { name: 'export' },
  visual_inspect: { name: 'visualInspect' },
  get_document_history: { name: 'history' },
  preview_revert: { name: 'previewRevert' },
  revert_document: { name: 'revert' },
  redo_document: { name: 'redo' },
  export_original_document: { name: 'exportOriginal' },
  restore_original_document: { name: 'restoreOriginal' },
  validate_document: { name: 'validate' },
  get_stats: { name: 'stats' },
  sanitize_document: { name: 'sanitize' },
  normalize_document: { name: 'normalize' },
  import_document: { name: 'importFile' },
  describe_operation: { static: true, name: 'describeOperation' },
};

describe('every tool has a method of Document', () => {
  const published = readdirSync(join(process.cwd(), 'schemas/mcp')).filter((f) => f.endsWith('.json') && !f.startsWith('_')).map((f) => f.replace(/\.json$/, ''));
  it('lists the 22 tools', () => {
    expect(Object.keys(TOOL_METHODS).sort()).toEqual(published.sort());
  });
  for (const tool of published) {
    it(tool, () => {
      const entry = TOOL_METHODS[tool];
      expect(entry, `${tool} has no method listed`).toBeDefined();
      const holder = entry.static ? (Document as unknown as Record<string, unknown>) : (Document.prototype as unknown as Record<string, unknown>);
      expect(typeof holder[entry.name], `Document.${entry.name}`).toBe('function');
    });
  }
});

describe('the methods keep the document and its session in step (self-review)', () => {
  async function savedTwice(name: string) {
    const file = join(dir, name);
    const original = createBlankDocxBuffer('blank');
    writeFileSync(file, original);
    const doc = await Document.open(file, { history: true });
    await doc.compose('# Plan\n\nFirst version.\n');
    await doc.save();
    const hit = (await doc.search('First version')).hits[0];
    await doc.replace(hit.nodeId as string, 'Second version.');
    await doc.save();
    return { doc, file, original };
  }

  it('restoreOriginal puts the original in the document that the program holds', async () => {
    const { doc, file, original } = await savedTwice('restore.docx');
    await doc.restoreOriginal();
    expect(await doc.toMarkdown()).not.toContain('version');
    expect(readFileSync(file).equals(original)).toBe(true);
    expect(doc.isDirty).toBe(false);
    // The held document still edits and saves after the restore.
    await doc.compose('Back again.\n');
    await doc.save();
    expect(await doc.toMarkdown()).toContain('Back again');
    await doc.close();
  });

  it('revert refuses unsaved edits and discardUnsaved drops them, as the tool does', async () => {
    const { doc } = await savedTwice('unsaved.docx');
    await doc.compose('Unsaved line.\n');
    expect(doc.isDirty).toBe(true);
    await expect(doc.revert({ steps: 1 })).rejects.toMatchObject({ code: 'E_CONFLICT' });
    await doc.revert({ steps: 1, discardUnsaved: true });
    const text = await doc.toMarkdown();
    expect(text).not.toContain('Unsaved line');
    expect(text).toContain('First version');
    expect(doc.isDirty).toBe(false);
    await doc.close();
  });

  it('history follows the file after save to another path', async () => {
    const { doc } = await savedTwice('moved.docx');
    const moved = join(dir, 'moved-copy.docx');
    await doc.save(moved);
    expect(doc.path).toBe(moved);
    const history = await doc.history();
    expect(history.documentPath).toBe(moved);
    await doc.close();
  });

  it('calls that run together keep their order, and a closed document says so', async () => {
    const { doc } = await savedTwice('order.docx');
    const [a, b] = await Promise.all([doc.history(), doc.previewRevert({ steps: 1 })]);
    expect(a.totalCommits).toBeGreaterThanOrEqual(2);
    expect(b).toBeTruthy();
    await doc.close();
    await expect(doc.history()).rejects.toBeInstanceOf(AstraError);
  });
});
