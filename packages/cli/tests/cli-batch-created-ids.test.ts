/**
 * The batch reply names what it added, under ids that the next call finds in the saved file.
 */
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { run } from '../src/cli';
import { AdmZip, DocxParser } from '@attentionform/astra-engine';

let dir: string;
beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-cli-created-ids-'));
  fs.writeFileSync(path.join(dir, 'd.docx'), DocxParser.createNewDocument('blank').rezip());
  vi.spyOn(console, 'log').mockImplementation(() => undefined);
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
});
afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(dir, { recursive: true, force: true });
});

interface Reply { ok: boolean; createdNodeIds: string[]; results: { index: number; createdNodeIds: string[] }[] }

async function batch(operations: unknown[]): Promise<Reply> {
  const ops = path.join(dir, 'ops.json');
  fs.writeFileSync(ops, JSON.stringify({ operations }));
  vi.mocked(console.log).mockClear();
  const code = await run(['batch', path.join(dir, 'd.docx'), ops, '--json']);
  const out = vi.mocked(console.log).mock.calls.map((c) => String(c[0])).join('\n');
  expect(code, out).toBe(0);
  return JSON.parse(out.slice(out.indexOf('{'))) as Reply;
}

describe('batch reply ids', () => {
  it('names a paragraph, a table and an equation so that the next call can edit them', async () => {
    const made = await batch([
      { action: 'insert', type: 'paragraph', anchor: 'end', text: 'First words', id: 'mine' },
      { action: 'insert', type: 'table', anchor: 'end', position: 'after', rows: [['a', 'b']] },
      { action: 'equation', operation: 'insert', anchor: 'end', latex: 'a+b' },
    ]);
    expect(made.results.map((r) => r.createdNodeIds.length)).toEqual([1, 1, 1]);
    expect(made.createdNodeIds).not.toContain('mine');
    const [paragraph, table, equation] = made.results.map((r) => r.createdNodeIds[0]);

    await batch([
      { action: 'replace', target: paragraph, find: 'First', text: 'Second' },
      { action: 'table', operation: 'updateCell', target: table, rowIndex: 1, colIndex: 2, text: 'changed cell' },
      { action: 'equation', operation: 'replace', target: equation, latex: 'x-y' },
    ]);
    const xml = new AdmZip(fs.readFileSync(path.join(dir, 'd.docx'))).readAsText('word/document.xml');
    expect(xml).toContain('Second');
    expect(xml).toContain('changed cell');
    expect(xml).toContain('<m:t>x-y</m:t>');
  });

  it('leaves the ids out when nothing was added', async () => {
    const [target] = (await batch([{ action: 'insert', type: 'paragraph', anchor: 'end', text: 'words' }])).createdNodeIds;
    const reply = await batch([{ action: 'replace', target, find: 'words', text: 'other' }]);
    expect(reply.createdNodeIds).toBeUndefined();
  });
});
