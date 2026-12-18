/** `astra session`: many steps against one open document through a background process (row 57), with the real daemon. */
import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { spawn, spawnSync } from 'child_process';
import * as fs from 'fs';
import * as net from 'net';
import * as os from 'os';
import * as path from 'path';

const CLI_JS = path.resolve(__dirname, '../dist/cli.js');
let dir: string;
let env: NodeJS.ProcessEnv;

const run = (args: string[], input?: string) => {
  const res = spawnSync(process.execPath, [CLI_JS, ...args], { encoding: 'utf8', input, env, timeout: 60_000, maxBuffer: 64 * 1024 * 1024 });
  return { status: res.status ?? 99, stdout: res.stdout ?? '', stderr: res.stderr ?? '' };
};
const runAsync = (args: string[]) =>
  new Promise<{ status: number; stdout: string }>((resolve) => {
    const child = spawn(process.execPath, [CLI_JS, ...args], { env, stdio: ['ignore', 'pipe', 'ignore'] });
    let stdout = '';
    child.stdout.on('data', (d: Buffer) => (stdout += d.toString('utf8')));
    child.on('close', (code) => resolve({ status: code ?? 99, stdout }));
  });
const texts = (docx: string): string[] =>
  run(['inspect', docx, '--fidelity', 'compact', '--no-legend']).stdout
    .split('\n')
    .filter((l) => / \| \d+ \| /.test(l))
    .map((l) => (l.split(' | ')[5] ?? '').replace(/\s*\|$/, '').trim());
const append = (text: string) => JSON.stringify([{ action: 'insert', type: 'paragraph', text, anchor: 'end' }]);
const sessionOf = (out: string): string => /^SESSION (sess_\S+)/m.exec(out)?.[1] ?? '';

describe('astra session', () => {
  let doc: string;
  beforeAll(() => {
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-cli-session-'));
    env = { ...process.env, ASTRA_SESSION_DIR: path.join(dir, 'daemon'), ASTRA_SESSION_IDLE_MS: '600000' };
    doc = path.join(dir, 'doc.docx');
    const md = path.join(dir, 'doc.md');
    fs.writeFileSync(md, '# Plan\n\nStart.\n');
    expect(run(['create', doc, '--from-md', md]).status).toBe(0);
  });
  afterAll(() => {
    run(['session', 'stop', '--force']);
    fs.rmSync(dir, { recursive: true, force: true });
  });

  it('says it is not running before open, and a step then answers E_NOT_FOUND with the way back', () => {
    expect(run(['session', 'status']).stdout).toContain('not running');
    const r = run(['session', 'batch', 'sess_none', '-'], append('x'));
    expect(r.status).toBe(1);
    expect(r.stderr).toContain('E_NOT_FOUND');
    expect(r.stderr).toContain('session open');
  });

  it('open, several steps, the file changes only at save, and the steps run against the one open document', async () => {
    const opened = run(['session', 'open', doc]);
    expect(opened.status).toBe(0);
    const id = sessionOf(opened.stdout);
    expect(id).toMatch(/^sess_/);
    expect(run(['session', 'status']).stdout).toContain('running');
    const before = fs.readFileSync(doc);

    expect(run(['session', 'batch', id, '-'], append('First step.')).status).toBe(0);
    const second = run(['--json', 'session', 'batch', id, '-'], JSON.stringify({ operations: JSON.parse(append('Second step.')) }));
    expect(second.status).toBe(0);
    expect((JSON.parse(second.stdout.trim().split('\n').pop() as string).result as { revision: number }).revision).toBe(3);
    const seen = run(['session', 'call', id, 'search_content', JSON.stringify({ query: 'Second step' })]);
    expect(seen.status).toBe(0);
    expect(seen.stdout).toContain('Second step');
    expect(fs.readFileSync(doc).equals(before)).toBe(true);

    const saved = run(['session', 'save', id]);
    expect(saved.status).toBe(0);
    expect(texts(doc)).toEqual(['Plan', 'Start.', 'First step.', 'Second step.']);
    // The session stays open after save.
    expect(run(['session', 'batch', id, '-'], append('Third step.')).status).toBe(0);
    expect(texts(doc)).toHaveLength(4);
    expect(run(['session', 'save', id, '--out', path.join(dir, 'copy.docx')]).status).toBe(0);
    expect(texts(path.join(dir, 'copy.docx'))).toHaveLength(5);

    // A closed session is gone: the answer names the fix.
    expect(run(['session', 'close', id]).status).toBe(0);
    const gone = run(['session', 'batch', id, '-'], append('late'));
    expect(gone.status).toBe(1);
    expect(gone.stderr).toMatch(/E_SESSION|Unknown session/);
    expect(gone.stderr).toContain('open_document');
  });

  it('runs commands for one session one after the other, in the order they arrive', async () => {
    const id = sessionOf(run(['session', 'open', doc]).stdout);
    const results = await Promise.all(
      [1, 2, 3, 4].map(async (n) => {
        const file = path.join(dir, `ops-${n}.json`);
        fs.writeFileSync(file, append(`Parallel ${n}.`));
        return runAsync(['--json', 'session', 'batch', id, file]);
      }),
    );
    expect(results.map((r) => r.status)).toEqual([0, 0, 0, 0]);
    const revisions = results.map((r) => (JSON.parse(r.stdout.trim().split('\n').pop() as string).result as { revision: number }).revision).sort();
    expect(revisions).toEqual([2, 3, 4, 5]);
    expect(run(['session', 'close', id]).status).toBe(0);
  });

  it('refuses stop while a session is open (the edits would be lost), and --force drops them', () => {
    const id = sessionOf(run(['session', 'open', doc]).stdout);
    expect(run(['session', 'batch', id, '-'], append('unsaved')).status).toBe(0);
    const refused = run(['session', 'stop']);
    expect(refused.status).toBe(1);
    expect(refused.stderr).toContain('E_CONFLICT');
    expect(refused.stderr).toContain('--force');
    expect(run(['session', 'status']).stdout).toContain('running');
    expect(texts(doc)).not.toContain('unsaved');
    expect(run(['session', 'stop', '--force']).stdout).toContain('stopped');
    expect(run(['session', 'status']).stdout).toContain('not running');
    // Stop returns only when the daemon has gone, so an open right after starts a new one that works.
    const again = run(['session', 'open', doc]);
    expect(again.status).toBe(0);
    expect(run(['session', 'stop', '--force']).status).toBe(0);
  });

  it('session call with no tool or a wrong one lists the tools, and does not say that documents are gone', () => {
    for (const args of [['session', 'call'], ['session', 'call', 'foo']]) {
      const r = run(args);
      expect(r.status).toBe(2);
      // The names as `call` takes them, without the whole help after them.
      expect(r.stderr).toContain('inspect_document, search_content');
      expect(r.stderr).not.toContain('unsaved edits');
      expect(r.stderr).not.toContain('Commands (');
    }
  });

  it('session call new_document starts the daemon when none runs', () => {
    expect(run(['session', 'status']).stdout).toContain('not running');
    const made = run(['session', 'call', 'new_document', '{}']);
    expect(made.stderr).toBe('');
    expect(made.status).toBe(0);
    expect(run(['session', 'stop', '--force']).status).toBe(0);
  });

  it('after a crash the next command says the unsaved edits are gone, and open starts again', () => {
    const id = sessionOf(run(['session', 'open', doc]).stdout);
    const state = JSON.parse(fs.readFileSync(path.join(env.ASTRA_SESSION_DIR as string, 'state.json'), 'utf8')) as { pid: number };
    process.kill(state.pid, 'SIGKILL');
    for (let i = 0; i < 100; i++) {
      try {
        process.kill(state.pid, 0);
      } catch {
        break;
      }
      spawnSync(process.execPath, ['-e', 'setTimeout(()=>{},50)']);
    }
    const r = run(['session', 'batch', id, '-'], append('lost'));
    expect(r.status).toBe(1);
    expect(r.stderr).toContain('E_NOT_FOUND');
    expect(r.stderr).toContain('unsaved edits');
    expect(r.stderr).toContain('session open');
    expect(run(['session', 'status']).stdout).toContain('not running');
    expect(run(['session', 'open', doc]).status).toBe(0);
    expect(run(['session', 'stop', '--force']).status).toBe(0);
  });

  it.skipIf(process.platform === 'win32')('keeps its socket and state private, and refuses a client with the wrong token', async () => {
    expect(run(['session', 'open', doc]).status).toBe(0);
    const folder = env.ASTRA_SESSION_DIR as string;
    expect(fs.statSync(folder).mode & 0o777).toBe(0o700);
    expect(fs.statSync(path.join(folder, 'state.json')).mode & 0o777).toBe(0o600);
    expect(fs.statSync(path.join(folder, 'd.sock')).mode & 0o777).toBe(0o600);
    const reply = await new Promise<string>((resolve, reject) => {
      const c = net.createConnection(path.join(folder, 'd.sock'));
      let got = '';
      c.on('data', (d: Buffer) => (got += d.toString('utf8')));
      c.on('close', () => resolve(got));
      c.on('error', reject);
      c.write(`${JSON.stringify({ token: 'x'.repeat(48) })}\n${JSON.stringify({ id: '1', method: 'tools' })}\n`);
    });
    expect(reply).toContain('E_SANDBOX');
    expect(reply).not.toContain('"tools"');
    expect(run(['session', 'stop', '--force']).status).toBe(0);
  });

  it('a result over the 4 MiB inline limit is read from its spill file, which is then deleted (round 2 review)', () => {
    const big = path.join(dir, 'big.docx');
    const md = path.join(dir, 'big.md');
    fs.writeFileSync(md, '# Big\n\nStart.\n');
    expect(run(['create', big, '--from-md', md]).status).toBe(0);
    const opened = sessionOf(run(['session', 'open', big]).stdout);
    expect(opened).not.toBe('');
    const chunk = 'x'.repeat(300_000);
    const ops = Array.from({ length: 16 }, (_, i) => ({ action: 'insert', type: 'paragraph', text: `${i} ${chunk}`, anchor: 'end' }));
    expect(run(['session', 'batch', opened, '-'], JSON.stringify(ops)).status).toBe(0);
    const spills = (): string[] =>
      fs.readdirSync(os.tmpdir()).filter((n) => n.startsWith('astra-worker-')).flatMap((d) => (fs.existsSync(path.join(os.tmpdir(), d)) ? fs.readdirSync(path.join(os.tmpdir(), d)).filter((f) => f.startsWith('result-')) : []));
    const before = spills().length;
    const plain = run(['session', 'call', opened, 'export_document', '{"format":"markdown"}']);
    expect(plain.status, plain.stderr).toBe(0);
    expect(plain.stdout).not.toMatch(/^undefined/);
    expect(plain.stdout.length).toBeGreaterThan(4 * 1024 * 1024);
    expect(JSON.parse(plain.stdout)).toMatchObject({ ok: true });
    const json = JSON.parse(run(['--json', 'session', 'call', opened, 'export_document', '{"format":"markdown"}']).stdout);
    expect(json.ok).toBe(true);
    expect(JSON.stringify(json.result).length).toBeGreaterThan(4 * 1024 * 1024);
    expect(spills().length).toBe(before);
    run(['session', 'close', opened]);
  });

  it('rejects bad arguments with exit 2 and has help', () => {
    expect(run(['session']).status).toBe(2);
    expect(run(['session', 'open']).status).toBe(2);
    expect(run(['session', 'open', doc, '--nope']).status).toBe(2);
    const help = run(['session', '--help']);
    expect(help.status).toBe(0);
    expect(help.stdout).toContain('session daemon');
    expect(run(['help', 'session']).stdout).toBe(help.stdout);
  });
});
