/**
 * A render that stalls or fails: one time limit for all attempts, the whole process tree ended, and `E_RENDER` with one remedy
 * through every way in. A fake `soffice` stands in for LibreOffice (POSIX scripts).
 */
import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { EventEmitter } from 'events';
import {
  convertDocxToPdf,
  DocxParser,
  ENGINE_ERROR_CODES,
  renderDocxToImages,
  RenderError,
  resetPdfBackendCache,
} from '@attentionform/astra-engine';
import { killProcessTree } from '../../packages/engine/src/visual/ps-runner';
import { Document } from '../../packages/engine/src/index';
import { startHttpServer } from '../../packages/mcp-server/src/http';
import { run as runCli, EXIT_FAIL } from '../../packages/cli/src/cli';

let dir: string;
let spawns: string;
let pids: string;
let savedPath: string | undefined;
let savedTmp: string | undefined;

/** Writes `<dir>/soffice`, which logs its start, then runs `body`. */
function fakeSoffice(body: string): string {
  const file = path.join(dir, 'soffice');
  fs.writeFileSync(file, `#!/bin/sh\necho run >> "${spawns}"\n${body}\n`, { mode: 0o755 });
  return file;
}
/** Stalls in a helper process of its own, as soffice does with soffice.bin. */
const STALL = (): string => `sleep 30 &\necho $! >> "${pids}"\nwait`;
const starts = (): number => (fs.existsSync(spawns) ? fs.readFileSync(spawns, 'utf8').trim().split('\n').length : 0);
const helperPids = (): number[] => fs.readFileSync(pids, 'utf8').trim().split('\n').map(Number);

/** True when the process is gone; a killed one may stay a moment until its parent reaps it. */
async function gone(pid: number): Promise<boolean> {
  for (let i = 0; i < 40; i++) {
    try {
      process.kill(pid, 0);
      if (fs.readFileSync(`/proc/${pid}/stat`, 'utf8').split(') ')[1]?.startsWith('Z')) return true;
    } catch {
      return true;
    }
    await new Promise((r) => setTimeout(r, 50));
  }
  return false;
}

const blank = (): Buffer => DocxParser.createNewDocument('blank').rezip();
const remedies = (text: string): number => (text.match(/Remedy:/g) ?? []).length;

beforeEach(() => {
  dir = fs.realpathSync.native(fs.mkdtempSync(path.join(os.tmpdir(), 'astra-render-fail-')));
  spawns = path.join(dir, 'spawns.log');
  pids = path.join(dir, 'pids.log');
  savedPath = process.env.PATH;
  savedTmp = process.env.ASTRA_TMPDIR;
  process.env.PATH = `${dir}${path.delimiter}${savedPath ?? ''}`;
  process.env.ASTRA_TMPDIR = path.join(dir, 'tmp');
  resetPdfBackendCache();
});

afterEach(() => {
  vi.restoreAllMocks();
  process.env.PATH = savedPath;
  if (savedTmp === undefined) delete process.env.ASTRA_TMPDIR;
  else process.env.ASTRA_TMPDIR = savedTmp;
  resetPdfBackendCache();
  if (fs.existsSync(pids)) {
    for (const pid of helperPids()) {
      try {
        process.kill(pid, 'SIGKILL');
      } catch {
        /* gone, as it should be */
      }
    }
  }
  fs.rmSync(dir, { recursive: true, force: true });
});

describe.skipIf(process.platform === 'win32')('a stalled PDF export', () => {
  it('ends at its one time limit: one start, no fallback after it, the helper process ended, one remedy', async () => {
    fakeSoffice(STALL());
    const out = path.join(dir, 'out.pdf');
    const began = Date.now();
    const err = (await convertDocxToPdf(blank(), out, { renderer: 'libreoffice', timeoutMs: 1000 }).catch((e: unknown) => e)) as RenderError;
    expect(Date.now() - began).toBeLessThan(3000);
    expect(err).toBeInstanceOf(RenderError);
    expect(err.code).toBe('E_RENDER');
    expect(err.message).toContain('did not finish within 1000 ms');
    expect(remedies(err.message)).toBe(1);
    expect(err.message).toContain(err.remedy);
    expect(err.remedy).not.toContain('accept revisions');
    expect(starts()).toBe(1);
    expect(fs.existsSync(out)).toBe(false);
    for (const pid of helperPids()) expect(await gone(pid)).toBe(true);
  }, 30000);

  it('shares the limit between retries and the untagged attempt', async () => {
    fakeSoffice('sleep 0.6\nexit 1');
    const began = Date.now();
    await expect(convertDocxToPdf(blank(), path.join(dir, 'out.pdf'), { renderer: 'libreoffice', timeoutMs: 1000 })).rejects.toMatchObject({ code: 'E_RENDER' });
    expect(Date.now() - began).toBeLessThan(2500);
  }, 30000);

  it('page images have the same limit and end the same processes', async () => {
    const soffice = fakeSoffice(STALL());
    const pdftoppm = path.join(dir, 'pdftoppm');
    fs.writeFileSync(pdftoppm, '#!/bin/sh\nexit 0\n', { mode: 0o755 });
    const began = Date.now();
    await expect(
      renderDocxToImages(blank(), { sofficeBin: soffice, pdftoppmBin: pdftoppm, renderer: 'libreoffice', pdfToImage: 'poppler', timeoutMs: 1000 })
    ).rejects.toMatchObject({ code: 'E_RENDER' });
    expect(Date.now() - began).toBeLessThan(3000);
    expect(starts()).toBe(1);
    for (const pid of helperPids()) expect(await gone(pid)).toBe(true);
  }, 30000);
});

describe.skipIf(process.platform === 'win32')('an interrupted render', () => {
  it('ends the processes it started when this program is told to stop', async () => {
    fakeSoffice(STALL());
    // Another listener, so that the signal is not sent on to the test runner.
    const other = (): void => undefined;
    process.on('SIGINT', other);
    try {
      const listeners = process.listenerCount('SIGINT');
      const run = convertDocxToPdf(blank(), path.join(dir, 'out.pdf'), { renderer: 'libreoffice', timeoutMs: 20000 }).catch((e: unknown) => e);
      for (let i = 0; i < 100 && !fs.existsSync(pids); i++) await new Promise((r) => setTimeout(r, 50));
      const [helper] = helperPids();
      process.emit('SIGINT', 'SIGINT');
      expect(await gone(helper)).toBe(true);
      expect(await run).toMatchObject({ code: 'E_RENDER' });
      // Neither tried again nor drawn without tags.
      expect(starts()).toBe(1);
      expect(process.listenerCount('SIGINT')).toBe(listeners);
    } finally {
      process.removeListener('SIGINT', other);
    }
  }, 30000);
});

describe('ending a process tree on Windows', () => {
  it('asks taskkill for the tree while the parent still runs, and kills the parent only afterwards', () => {
    const order: string[] = [];
    const taskkill = new EventEmitter();
    const run = vi.fn((_file: string, args: string[]) => {
      order.push(args.join(' '));
      return taskkill;
    });
    killProcessTree({ pid: 4321, kill: () => (order.push('kill parent'), true) }, 'win32', run as never);
    expect(order).toEqual(['/PID 4321 /T /F']);
    taskkill.emit('exit', 0);
    expect(order).toEqual(['/PID 4321 /T /F', 'kill parent']);
  });
});

describe.skipIf(process.platform === 'win32')('E_RENDER through every way in', () => {
  it('is an engine code', () => {
    expect(ENGINE_ERROR_CODES).toContain('E_RENDER');
  });

  it('command line: E_RENDER with one remedy, nothing on stderr', async () => {
    fakeSoffice('exit 1');
    const file = path.join(dir, 'a.docx');
    fs.writeFileSync(file, blank());
    const log = vi.spyOn(console, 'log').mockImplementation(() => undefined);
    const error = vi.spyOn(console, 'error').mockImplementation(() => undefined);
    const raw = vi.spyOn(process.stderr, 'write').mockImplementation(() => true);
    const code = await runCli(['--json', 'export', file, '--format', 'pdf', '--renderer', 'libreoffice', '-o', path.join(dir, 'a.pdf')]);
    expect(code).toBe(EXIT_FAIL);
    const reply = JSON.parse(String(log.mock.calls[0][0]));
    expect(reply.code).toBe('E_RENDER');
    expect(reply.error).not.toContain('Remedy:');
    expect(reply.error).not.toContain('astra inspect');
    expect(reply.remedy).toContain('HTML');
    expect(reply.remedy).not.toContain('astra inspect');
    expect(error).not.toHaveBeenCalled();
    expect(raw).not.toHaveBeenCalled();
  }, 30000);

  it('TypeScript Document.toPdf: E_RENDER, not E_DEPENDENCY', async () => {
    const binary = fakeSoffice('exit 1');
    const doc = await Document.create({ markdown: '# A\n' });
    await expect(doc.toPdf({ binary, renderer: 'libreoffice' })).rejects.toMatchObject({ code: 'E_RENDER' });
    await doc.close();
  }, 30000);

  it('HTTP: its own status', async () => {
    fakeSoffice('exit 1');
    const saved = process.env.ASTRA_RENDERER;
    process.env.ASTRA_RENDERER = 'libreoffice';
    const token = 'test-token-0123456789abcdef-0123456789';
    const server = await startHttpServer({ token, port: 0, workDir: path.join(dir, 'sessions') });
    try {
      const call = async (route: string, body: Buffer | object) => {
        const res = await fetch(`http://127.0.0.1:${server.port}${route}`, {
          method: 'POST',
          headers: { Authorization: `Bearer ${token}`, ...(Buffer.isBuffer(body) ? {} : { 'Content-Type': 'application/json' }) },
          body: (Buffer.isBuffer(body) ? body : JSON.stringify(body)) as never,
        });
        return { status: res.status, json: (await res.json()) as Record<string, string> };
      };
      const { json } = await call('/v1/documents', blank());
      const reply = await call('/v1/tools/export_document', { sessionId: json.sessionId, format: 'pdf', outPath: 'a.pdf' });
      expect(reply.json.code).toBe('E_RENDER');
      expect(reply.status).toBe(502);
      expect(reply.json.remedy).toContain('HTML');
    } finally {
      await server.close();
      if (saved === undefined) delete process.env.ASTRA_RENDERER;
      else process.env.ASTRA_RENDERER = saved;
    }
  }, 30000);
});
