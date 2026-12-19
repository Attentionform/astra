/**
 * Human output of `astra batch` names every table whose id changed, as old id and new id.
 */
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { run } from '../src/cli';
import { DocxParser } from '@attentionform/astra-engine';

let dir: string;
beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-cli-renamed-ids-'));
  fs.writeFileSync(path.join(dir, 'd.docx'), DocxParser.createNewDocument('blank').rezip());
  vi.spyOn(console, 'log').mockImplementation(() => undefined);
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
});
afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(dir, { recursive: true, force: true });
});

async function runBatch(operations: unknown[], extraArgs: string[] = []): Promise<{ code: number; out: string }> {
  const ops = path.join(dir, 'ops.json');
  fs.writeFileSync(ops, JSON.stringify({ operations }));
  vi.mocked(console.log).mockClear();
  const code = await run(['batch', path.join(dir, 'd.docx'), ops, ...extraArgs]);
  const out = vi.mocked(console.log).mock.calls.map((c) => String(c[0])).join('\n');
  return { code, out };
}

describe('batch human output renamed table ids', () => {
  it('prints old and new table id when deleting the first row renames a table', async () => {
    const made = await runBatch(
      [{ action: 'insert', type: 'table', anchor: 'end', position: 'after', rows: [['a1', 'b1'], ['a2', 'b2']] }],
      ['--json']
    );
    expect(made.code, made.out).toBe(0);
    const oldId = JSON.parse(made.out.slice(made.out.indexOf('{')))['createdNodeIds'][0] as string;

    const deleted = await runBatch([{ action: 'table', operation: 'deleteRow', target: oldId, index: 1 }]);
    expect(deleted.code, deleted.out).toBe(0);
    expect(deleted.out).toContain(oldId);
    expect(deleted.out).toMatch(new RegExp(`${oldId}\\s*->\\s*t_[0-9A-F]{8}`));
  });
});
