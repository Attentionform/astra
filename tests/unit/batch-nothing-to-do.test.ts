/** A delete of an id that is not there succeeds, and leaves the file and its history as they were. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { spawnSync } from 'child_process';
import AdmZip from 'adm-zip';
import { run } from '../../packages/cli/src/cli';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { toolTable } from '../../packages/engine/src/tool-layer/tool-table';

let dir: string;
let said: string;
const at = (name: string) => path.join(dir, name);

beforeEach(async () => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-nothing-'));
  said = '';
  vi.spyOn(console, 'log').mockImplementation((...line) => void (said += `${line.join(' ')}\n`));
  vi.spyOn(console, 'error').mockImplementation((...line) => void (said += `${line.join(' ')}\n`));
  await run(['create', at('a.docx')]);
  await run(['append', at('a.docx'), 'Hello']);
  await run(['history', at('a.docx'), '--init']);
  fs.writeFileSync(at('ops.json'), JSON.stringify([{ action: 'delete', target: 'NOPE' }]));
});

afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(dir, { recursive: true, force: true });
});

const commits = async () => {
  said = '';
  await run(['history', at('a.docx')]);
  return /(\d+) commits?/.exec(said)?.[1];
};

describe('a batch that finds nothing to delete', () => {
  it('writes nothing and records nothing, and says which id was not there', async () => {
    const before = fs.readFileSync(at('a.docx'));
    const recorded = await commits();
    said = '';
    expect(await run(['batch', at('a.docx'), at('ops.json')])).toBe(0);
    expect(said).toMatch(/applied=0 skipped=1/);
    expect(said).toContain('there is no NOPE');
    expect(fs.readFileSync(at('a.docx')).equals(before)).toBe(true);
    expect(await commits()).toBe(recorded);
  });

  it('still makes the file that --out names, as it was', async () => {
    expect(await run(['batch', at('a.docx'), at('ops.json'), '--out', at('b.docx')])).toBe(0);
    expect(fs.readFileSync(at('b.docx')).equals(fs.readFileSync(at('a.docx')))).toBe(true);
  });

  it('still strips macros when asked to', async () => {
    const zip = new AdmZip(at('a.docx'));
    zip.addFile('word/vbaProject.bin', Buffer.from('macro'));
    zip.writeZip(at('m.docx'));
    expect(await run(['batch', at('m.docx'), at('ops.json'), '--strip-macros'])).toBe(0);
    expect(new AdmZip(at('m.docx')).getEntry('word/vbaProject.bin')).toBeNull();
  });

  it('writes nothing with --allow-macros either, which strips nothing', async () => {
    const before = fs.readFileSync(at('a.docx'));
    expect(await run(['batch', at('a.docx'), at('ops.json'), '--allow-macros'])).toBe(0);
    expect(fs.readFileSync(at('a.docx')).equals(before)).toBe(true);
  });

  it('writes nothing from a stream either', async () => {
    const before = fs.readFileSync(at('a.docx'));
    const recorded = await commits();
    // A stream is read from standard input, so this one runs the built program.
    const input = `${JSON.stringify([{ action: 'delete', target: 'NOPE' }])}\n{"control":"save"}\n`;
    const ran = spawnSync(process.execPath, [path.resolve('packages/cli/dist/cli.js'), 'batch', at('a.docx'), '-', '--stream'], { input, encoding: 'utf8', timeout: 60_000 });
    expect(ran.status, ran.stderr).toBe(0);
    expect(fs.readFileSync(at('a.docx')).equals(before)).toBe(true);
    expect(await commits()).toBe(recorded);
  });

  it('leaves a session as it was', async () => {
    const before = process.env.ASTRA_EXTRA_DOC_ROOTS;
    process.env.ASTRA_EXTRA_DOC_ROOTS = dir;
    try {
      const store = createMcpSessionStore();
      const tools = toolTable();
      const opened = (await tools['open_document'].handler(store, { path: at('a.docx') })) as { sessionId: string };
      const revision = store.get(opened.sessionId)!.revision;
      const result = (await tools['execute_batch'].handler(store, { sessionId: opened.sessionId, operations: [{ action: 'delete', target: 'NOPE' }] })) as Record<string, unknown>;
      expect(result).toMatchObject({ ok: true, appliedCount: 0, revision, skippedIds: ['NOPE'] });
      expect(JSON.stringify(result.warnings)).toContain('there is no NOPE');
      expect(store.isDirty(store.get(opened.sessionId)!)).toBe(false);
    } finally {
      if (before === undefined) delete process.env.ASTRA_EXTRA_DOC_ROOTS;
      else process.env.ASTRA_EXTRA_DOC_ROOTS = before;
    }
  });
});
