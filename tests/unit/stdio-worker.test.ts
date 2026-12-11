import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { PassThrough } from 'node:stream';
import { mkdtempSync, mkdirSync, rmSync, writeFileSync, readFileSync, existsSync, symlinkSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { spawn } from 'node:child_process';
import { createBlankDocxBuffer } from '@attentionform/astra-engine';
import { runWorker, workerToolNames, WORKER_PROTOCOL_VERSION, getServedToolNames } from '../../packages/mcp-server/src/index';

type Line = Record<string, any>;

/** A worker on in-memory streams: `ask` sends a request and waits for the response with its id. */
function harness(options: Record<string, unknown> = {}) {
  const input = new PassThrough();
  const output = new PassThrough();
  const lines: Line[] = [];
  const waiters = new Map<string, (l: Line) => void>();
  let buffer = '';
  output.on('data', (d: Buffer) => {
    buffer += d.toString();
    let nl: number;
    while ((nl = buffer.indexOf('\n')) >= 0) {
      const line = JSON.parse(buffer.slice(0, nl)) as Line;
      buffer = buffer.slice(nl + 1);
      lines.push(line);
      const w = waiters.get(String(line.id));
      if (line.type === 'response' && w) { waiters.delete(String(line.id)); w(line); }
    }
  });
  const finished = runWorker({ input, output, ...options });
  const wait = (id: string) => new Promise<Line>((resolve) => {
    const seen = lines.find((l) => l.type === 'response' && String(l.id) === id);
    if (seen) resolve(seen); else waiters.set(id, resolve);
  });
  let n = 0;
  return {
    lines,
    send: (obj: unknown) => input.write(`${JSON.stringify(obj)}\n`),
    raw: (text: string) => input.write(text),
    ask: (method: string, params: unknown = {}, extra: Record<string, unknown> = {}) => {
      const id = `r${++n}`;
      input.write(`${JSON.stringify({ id, method, params, ...extra })}\n`);
      return wait(id);
    },
    waitFor: wait,
    end: () => { input.end(); return finished; },
  };
}

describe('the stdio worker', () => {
  let dir: string;
  let file: string;
  const prev = process.env.ASTRA_EXTRA_DOC_ROOTS;
  beforeAll(() => {
    dir = mkdtempSync(join(tmpdir(), 'astra-worker-test-'));
    file = join(dir, 'doc.docx');
    writeFileSync(file, createBlankDocxBuffer('blank'));
    process.env.ASTRA_EXTRA_DOC_ROOTS = dir;
  });
  afterAll(() => {
    if (prev === undefined) delete process.env.ASTRA_EXTRA_DOC_ROOTS; else process.env.ASTRA_EXTRA_DOC_ROOTS = prev;
    rmSync(dir, { recursive: true, force: true });
  });

  it('serves the same tools as the MCP server', () => {
    expect(workerToolNames().sort()).toEqual(getServedToolNames().sort());
  });

  it('starts with a ready line that names the protocol, the tools and the limits', async () => {
    const w = harness();
    await new Promise((r) => setTimeout(r, 20));
    expect(w.lines[0]).toMatchObject({ type: 'ready', protocol: WORKER_PROTOCOL_VERSION, server: 'astra-worker' });
    expect(w.lines[0].tools).toContain('execute_batch');
    expect(w.lines[0].limits.maxLineBytes).toBeGreaterThan(0);
    await w.end();
  });

  it('hello accepts its protocol and refuses another one', async () => {
    const w = harness();
    expect((await w.ask('hello', { protocol: [WORKER_PROTOCOL_VERSION] })).ok).toBe(true);
    const bad = await w.ask('hello', { protocol: [99] });
    expect(bad.ok).toBe(false);
    expect(bad.error.code).toBe('E_VERSION');
    await w.end();
  });

  it('opens, inspects, edits, searches, saves and closes a document, and keeps it in memory between requests', async () => {
    const w = harness();
    const open = await w.ask('open_document', { path: file });
    expect(open.ok, JSON.stringify(open)).toBe(true);
    const sessionId = open.result.sessionId as string;
    const inspect = await w.ask('inspect_document', { sessionId });
    expect(inspect.ok, JSON.stringify(inspect)).toBe(true);
    const batch = await w.ask('execute_batch', { sessionId, operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', text: 'Worker edit' }] });
    expect(batch.ok, JSON.stringify(batch)).toBe(true);
    const found = await w.ask('search_content', { sessionId, query: 'Worker edit' });
    expect(found.ok, JSON.stringify(found)).toBe(true);
    const out = join(dir, 'saved.docx');
    const saved = await w.ask('save_document', { sessionId, outPath: out });
    expect(saved.ok, JSON.stringify(saved)).toBe(true);
    expect(existsSync(out)).toBe(true);
    expect((await w.ask('close_document', { sessionId })).ok).toBe(true);
    await w.end();
  });

  it('answers a failing tool with a coded error and a remedy, and never crashes', async () => {
    const w = harness();
    const r = await w.ask('inspect_document', { sessionId: 'sess_nope' });
    expect(r.ok).toBe(false);
    expect(r.error.code).toMatch(/^E_/);
    expect(typeof r.error.message).toBe('string');
    expect((await w.ask('ping')).result.pong).toBe(true);
    await w.end();
  });

  it('refuses bad lines and requests without stopping', async () => {
    const w = harness();
    w.raw('this is not json\n');
    w.send({ method: 'ping' });
    w.send({ id: 'x', method: 'no_such_method' });
    w.send({ id: 'y', method: 'open_document', params: { path: 5 } });
    const x = await w.waitFor('x');
    expect(x.error.code).toBe('E_METHOD');
    const y = await w.waitFor('y');
    expect(y.error.code).toBe('E_VALIDATION');
    await new Promise((r) => setTimeout(r, 20));
    const protocol = w.lines.filter((l) => l.type === 'response' && l.error?.code === 'E_PROTOCOL');
    expect(protocol.length).toBe(2);
    expect((await w.ask('ping')).ok).toBe(true);
    await w.end();
  });

  it('skips a line that is longer than the limit and goes on', async () => {
    const w = harness({ maxLineBytes: 200 });
    w.raw(`${JSON.stringify({ id: 'big', method: 'ping', params: { pad: 'x'.repeat(500) } })}\n`);
    expect((await w.ask('ping')).ok).toBe(true);
    expect(w.lines.some((l) => l.error?.code === 'E_PROTOCOL' && /longer than 200/.test(l.error.message))).toBe(true);
    await w.end();
  });

  it('a request that waits too long for its turn gets E_TIMEOUT, and nothing was done', async () => {
    const w = harness({ maxInFlight: 1 });
    const first = w.ask('open_document', { path: file });
    const second = await w.ask('open_document', { path: file }, { timeoutMs: 1 });
    expect(second.ok).toBe(false);
    expect(second.error.code).toBe('E_TIMEOUT');
    expect(second.error.maybeApplied).toBe(false);
    expect((await first).ok).toBe(true);
    await w.end();
  });

  it('cancel stops a request that is waiting for its turn, and says that nothing was done', async () => {
    const w = harness({ maxInFlight: 1 });
    const first = w.ask('open_document', { path: file });
    const queued = w.ask('open_document', { path: file });
    const cancel = await w.ask('cancel', { id: 'r2' });
    expect(cancel.result.cancelled).toBe(true);
    const q = await queued;
    expect(q.ok).toBe(false);
    expect(q.error.code).toBe('E_CANCELLED');
    expect(q.error.maybeApplied).toBe(false);
    expect((await first).ok).toBe(true);
    expect((await w.ask('cancel', { id: 'r2' })).result.cancelled).toBe(false);
    await w.end();
  });

  it('a result larger than the inline limit goes to a file that the response names', async () => {
    const w = harness({ maxInlineBytes: 50, spillDir: dir });
    const open = await w.ask('open_document', { path: file });
    expect(open.resultPath).toBeTruthy();
    expect(open.result).toBeUndefined();
    const body = JSON.parse(readFileSync(open.resultPath, 'utf8'));
    expect(body.ok).toBe(true);
    expect(open.bytes).toBeGreaterThan(50);
    await w.end();
  });

  it('resultPath writes the result where the caller says, inside an allowed folder only', async () => {
    const w = harness();
    const target = join(dir, 'result.json');
    const ok = await w.ask('open_document', { path: file }, { resultPath: target });
    expect(ok.resultPath).toBe(target);
    expect(JSON.parse(readFileSync(target, 'utf8')).sessionId).toBeTruthy();
    const outside = await w.ask('open_document', { path: file }, { resultPath: join(tmpdir(), '..', 'outside.json') });
    expect(outside.ok).toBe(false);
    expect(outside.error.code).toBe('E_SANDBOX');
    await w.end();
  });

  it('refuses a resultPath that reaches outside the allowed folders through a symbolic link', async () => {
    const outside = mkdtempSync(join(tmpdir(), 'astra-worker-outside-'));
    try {
      symlinkSync(outside, join(dir, 'escape-link'));
      const w = harness();
      const r = await w.ask('open_document', { path: file }, { resultPath: join(dir, 'escape-link', 'pwn.json') });
      expect(r.ok).toBe(false);
      expect(r.error.code).toBe('E_SANDBOX');
      expect(existsSync(join(outside, 'pwn.json'))).toBe(false);
      // A link that points to a file does the same.
      writeFileSync(join(outside, 'target.json'), 'keep');
      symlinkSync(join(outside, 'target.json'), join(dir, 'leaf-link.json'));
      const leaf = await w.ask('open_document', { path: file }, { resultPath: join(dir, 'leaf-link.json') });
      expect(leaf.error?.code).toBe('E_SANDBOX');
      expect(readFileSync(join(outside, 'target.json'), 'utf8')).toBe('keep');
      // A folder that does not exist yet, under an allowed folder, is fine.
      const fresh = await w.ask('open_document', { path: file }, { resultPath: join(dir, 'new-folder', 'ok.json') });
      expect(fresh.ok).toBe(true);
      mkdirSync(join(dir, 'real'), { recursive: true });
      await w.end();
    } finally {
      rmSync(outside, { recursive: true, force: true });
    }
  });

  it('answers with the id exactly as it was sent: a number stays a number, and 8 and "8" are two requests', async () => {
    const w = harness();
    w.send({ id: 8, method: 'ping' });
    w.send({ id: '8', method: 'ping' });
    w.send({ id: 1.5, method: 'ping' });
    await new Promise((r) => setTimeout(r, 50));
    const ids = w.lines.filter((l) => l.type === 'response').map((l) => l.id);
    expect(ids).toEqual(expect.arrayContaining([8, '8', 1.5]));
    expect(ids.filter((i) => i === 8)).toHaveLength(1);
    // Two long requests with ids 8 and "8" do not collide.
    const open1 = w.send({ id: 9, method: 'open_document', params: { path: file } });
    const open2 = w.send({ id: '9', method: 'open_document', params: { path: file } });
    void open1; void open2;
    await new Promise((r) => setTimeout(r, 300));
    const nine = w.lines.filter((l) => l.type === 'response' && String(l.id) === '9');
    expect(nine.map((l) => typeof l.id).sort()).toEqual(['number', 'string']);
    expect(nine.every((l) => l.ok === true)).toBe(true);
    // Cancel names the request by its id with the same type.
    const w2 = harness({ maxInFlight: 1 });
    w2.send({ id: 1, method: 'open_document', params: { path: file } });
    w2.send({ id: 2, method: 'open_document', params: { path: file } });
    const c = await w2.ask('cancel', { id: 2 });
    expect(c.result.cancelled).toBe(true);
    await w.end();
    await w2.end();
  });

  it('requests for one document run in the order they were sent', async () => {
    const w = harness();
    const open = await w.ask('open_document', { path: file });
    const sessionId = open.result.sessionId as string;
    const ids: Promise<Line>[] = [];
    for (let i = 0; i < 5; i++) ids.push(w.ask('execute_batch', { sessionId, operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', text: `Line ${i}` }] }));
    const all = await Promise.all(ids);
    expect(all.every((r) => r.ok)).toBe(true);
    const text = (await w.ask('inspect_document', { sessionId, fidelity: 'standard' })).result;
    const flat = JSON.stringify(text);
    const positions = [0, 1, 2, 3, 4].map((i) => flat.indexOf(`Line ${i}`));
    expect(positions.every((p) => p >= 0)).toBe(true);
    expect([...positions].sort((a, b) => a - b)).toEqual(positions);
    await w.end();
  });

  it('shutdown answers, finishes the work in progress and returns 0; the end of input does the same', async () => {
    const a = harness();
    expect((await a.ask('shutdown')).result.closing).toBe(true);
    expect(await a.end()).toBe(0);
    const b = harness();
    expect(await b.end()).toBe(0);
  });
});

describe('astra --stdio-worker and astra mcp (the built program)', () => {
  const cli = join(process.cwd(), 'packages/cli/dist/cli.js');
  it('--stdio-worker talks the protocol on stdin and stdout and exits at the end of input', async () => {
    const child = spawn(process.execPath, [cli, '--stdio-worker'], { stdio: ['pipe', 'pipe', 'pipe'] });
    let out = '';
    child.stdout.on('data', (d) => { out += d; });
    child.stdin.write(`${JSON.stringify({ id: '1', method: 'ping' })}\n`);
    await new Promise((r) => setTimeout(r, 1500));
    child.stdin.end();
    const code: number = await new Promise((resolve) => child.on('exit', (c) => resolve(c ?? -1)));
    const lines = out.trim().split('\n').map((l) => JSON.parse(l) as Line);
    expect(lines[0].type).toBe('ready');
    expect(lines.find((l) => l.id === '1')?.result.pong).toBe(true);
    expect(code).toBe(0);
  });

  it('--stdio-worker refuses an option it does not know', async () => {
    const child = spawn(process.execPath, [cli, '--stdio-worker', '--bogus'], { stdio: ['ignore', 'pipe', 'pipe'] });
    let err = '';
    child.stderr.on('data', (d) => { err += d; });
    const code: number = await new Promise((resolve) => child.on('exit', (c) => resolve(c ?? -1)));
    expect(code).toBe(2);
    expect(err).toContain('--allowed-dir');
  });

  it('mcp --help prints the MCP server usage and exits 0', async () => {
    const child = spawn(process.execPath, [cli, 'mcp', '--help'], { stdio: ['ignore', 'pipe', 'pipe'] });
    let out = '';
    child.stdout.on('data', (d) => { out += d; });
    child.stderr.on('data', (d) => { out += d; });
    const code: number = await new Promise((resolve) => child.on('exit', (c) => resolve(c ?? -1)));
    expect(code).toBe(0);
    expect(out).toContain('Tools served');
  });
});

describe('folders of a client that shares a process with others (blind evaluation ISS-10)', () => {
  it('a folder named by one client is not allowed for another, and a session keeps the folders of the client that opened it', async () => {
    const saved = process.env.ASTRA_EXTRA_DOC_ROOTS;
    delete process.env.ASTRA_EXTRA_DOC_ROOTS;
    const base = mkdtempSync(join(tmpdir(), 'astra-roots-'));
    const folderA = join(base, 'a');
    const folderB = join(base, 'b');
    mkdirSync(folderA);
    mkdirSync(folderB);
    writeFileSync(join(folderA, 'one.docx'), createBlankDocxBuffer('blank'));
    writeFileSync(join(folderB, 'two.docx'), createBlankDocxBuffer('blank'));
    const { createMcpSessionStore } = await import('../../packages/engine/src/tool-layer/lib/session-store');
    const store = createMcpSessionStore();
    const sessionRoots = new Map<string, readonly string[]>();
    const a = harness({ store, keepSessions: true, extraRoots: [folderA], sessionRoots });
    const b = harness({ store, keepSessions: true, extraRoots: [folderB], sessionRoots });
    try {
      const opened = await a.ask('open_document', { path: join(folderA, 'one.docx') });
      expect(opened.ok, JSON.stringify(opened)).toBe(true);
      const sessionId = opened.result.sessionId as string;
      // Client B never named folder A.
      const refused = await b.ask('open_document', { path: join(folderA, 'one.docx') });
      expect(refused.ok).toBe(false);
      expect(refused.error.code).toBe('E_SANDBOX');
      expect((await b.ask('open_document', { path: join(folderB, 'two.docx') })).ok).toBe(true);
      // The session of A can still be saved by its own folder, from another client.
      const saved1 = await b.ask('save_document', { sessionId });
      expect(saved1.ok, JSON.stringify(saved1)).toBe(true);
    } finally {
      await a.end();
      await b.end();
      if (saved !== undefined) process.env.ASTRA_EXTRA_DOC_ROOTS = saved;
      rmSync(base, { recursive: true, force: true });
    }
  });
});
