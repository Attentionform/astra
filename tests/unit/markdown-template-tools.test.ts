/** A Markdown template through the library and the tools: the same file makes the same document (A23). */
import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { Document } from '../../packages/engine/src/api/document';
import { McpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { handleNewDocument } from '../../packages/engine/src/tool-layer/tools/new-document';

const SOURCE = '---\ntemplate: report\ntitle: Review {{quarter}}\nquarter: Q1\nclient:\n---\n\n## Summary\n\nFor {{client}} in {{quarter}}.\n';
let folder: string;
let file: string;
let roots: string | undefined;

beforeAll(() => {
  folder = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'astra-md-tools-')));
  file = path.join(folder, 'q.md');
  fs.writeFileSync(file, SOURCE);
  roots = process.env.ASTRA_EXTRA_DOC_ROOTS;
  process.env.ASTRA_EXTRA_DOC_ROOTS = folder;
});
afterAll(() => {
  if (roots === undefined) delete process.env.ASTRA_EXTRA_DOC_ROOTS;
  else process.env.ASTRA_EXTRA_DOC_ROOTS = roots;
  fs.rmSync(folder, { recursive: true, force: true });
});

describe('Document.create with a Markdown template', () => {
  it('fills the variables and leaves the rest as placeholders', async () => {
    const doc = await Document.create({ template: file, variables: { quarter: 'Q4' } });
    const text = JSON.stringify(await doc.read({ format: 'text' }));
    expect(text).toContain('Review Q4');
    expect(text).toContain('For [Client or audience] in Q4.');
  });

  it('refuses variables without a Markdown template, and Markdown beside one', async () => {
    await expect(Document.create({ template: 'report', variables: { a: 'b' } })).rejects.toThrow(/Markdown template/);
    await expect(Document.create({ template: file, markdown: 'x' })).rejects.toThrow(/brings its own Markdown/);
  });
});

describe('new_document with a Markdown template', () => {
  it('composes it and names what is left to fill', async () => {
    const result = await handleNewDocument(new McpSessionStore(), { template: file, variables: { client: 'Acme' }, outPath: path.join(folder, 'out.docx') });
    if (!result.ok) throw new Error(result.message);
    expect(result.placeholdersRemaining!.map((p) => p.text)).not.toContain('[client]');
    expect(result.placeholdersRemaining!.length).toBeGreaterThan(0);
    expect(fs.existsSync(path.join(folder, 'out.docx'))).toBe(true);
  });

  it('refuses variables without a Markdown template', async () => {
    const result = await handleNewDocument(new McpSessionStore(), { template: 'report', variables: { a: 'b' } });
    expect(result.ok).toBe(false);
  });
});
