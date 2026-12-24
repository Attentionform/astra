import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { spawnSync } from 'node:child_process';
import { existsSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { callLate } from '../helpers/mcp-lives';

/**
 * The standalone program (scripts/build-standalone.mjs) has the CLI, `astra mcp` and `astra --stdio-worker` in one file. These tests build it
 * and run it with a PATH that has no Node.js, so they show that nothing outside the file is needed (the validator is the one separate file,
 * found by OOXML_VALIDATOR_CLI here and beside the program in a release archive).
 * Skipped where Bun is not installed or the packages are not built.
 */
const REPO = path.resolve(__dirname, '..', '..');
const hasBun = spawnSync('bun', ['--version'], { encoding: 'utf8' }).status === 0;
const built = existsSync(path.join(REPO, 'packages/mcp-server/dist/serve.js')) && existsSync(path.join(REPO, 'packages/engine/dist/index.js'));

describe.skipIf(!hasBun || !built)('the standalone program', () => {
  let dir: string;
  let bin: string;
  const noNodeEnv = (): NodeJS.ProcessEnv => {
    const keep = ['/usr/bin', '/bin'].filter((p) => !existsSync(path.join(p, 'node')));
    return { ...process.env, PATH: keep.join(path.delimiter), ASTRA_EXTRA_DOC_ROOTS: dir };
  };
  const run = (args: string[], input?: string) =>
    spawnSync(bin, args, { cwd: dir, encoding: 'utf8', timeout: 60_000, killSignal: 'SIGKILL', input, env: noNodeEnv() });

  beforeAll(() => {
    dir = mkdtempSync(path.join(tmpdir(), 'astra-standalone-test-'));
    bin = path.join(dir, process.platform === 'win32' ? 'astra.exe' : 'astra');
    const r = spawnSync(process.execPath, [path.join(REPO, 'scripts/build-standalone.mjs'), '--out', bin], { encoding: 'utf8', timeout: 240_000 });
    if (r.status !== 0) throw new Error(`build failed: ${r.stdout}\n${r.stderr}`);
  }, 300_000);
  // Windows keeps a program locked for a moment after it has run.
  afterAll(() => rmSync(dir, { recursive: true, force: true, maxRetries: 20, retryDelay: 250 }));

  it('prints its version and help', () => {
    expect(run(['--version']).stdout).toMatch(/^astra \d+\.\d+\.\d+/);
    expect(run(['--help']).stdout).toContain('--stdio-worker');
  });

  it('creates, edits, inspects and searches a document', () => {
    const file = path.join(dir, 'a.docx');
    expect(run(['create', file]).status).toBe(0);
    expect(run(['batch', file, '--append', 'standalone text']).status).toBe(0);
    expect(run(['search', file, 'standalone']).stdout).toContain('standalone text');
    expect(run(['inspect', file, '--outline']).status).toBe(0);
  });

  it('searches with a regular expression, and stops a runaway pattern with E_QUOTA', () => {
    const file = path.join(dir, 'r.docx');
    expect(run(['create', file]).status).toBe(0);
    expect(run(['batch', file, '--append', 'alpha beta gamma']).status).toBe(0);
    const ok = run(['search', file, 'b[a-z]+', '--regex']);
    expect(ok.status, ok.stderr).toBe(0);
    expect(ok.stdout).toContain('alpha beta gamma');
    const bad = run(['search', file, '(', '--regex']);
    expect(bad.status).not.toBe(0);
    expect(`${bad.stdout}${bad.stderr}`).toMatch(/E_VALIDATION|invalid regular expression/);
    expect(`${bad.stdout}${bad.stderr}`).not.toMatch(/require is not defined/);
    const evil = path.join(dir, 'e.docx');
    expect(run(['create', evil]).status).toBe(0);
    expect(run(['batch', evil, '--append', `${'a'.repeat(40)}!`]).status).toBe(0);
    const started = Date.now();
    const runaway = run(['search', evil, '(a+)+$', '--regex']);
    expect(runaway.signal).toBeNull();
    expect(Date.now() - started).toBeLessThan(30_000);
    expect(`${runaway.stdout}${runaway.stderr}`).toMatch(/E_QUOTA|took too long/);
  });

  it('uses the style guides that are inside it', () => {
    const file = path.join(dir, 'g.docx');
    const r = run(['create', file, '--style-guide', 'legal']);
    expect(r.status, r.stderr).toBe(0);
  });

  it('runs the worker and the MCP server', () => {
    const w = run(['--stdio-worker'], `${JSON.stringify({ id: '1', method: 'ping' })}\n`);
    expect(w.status).toBe(0);
    expect(w.stdout).toContain('"pong":true');
    const m = run(['mcp', '--version']);
    expect(m.status).toBe(0);
    expect(m.stdout.trim()).toMatch(/^\d+\.\d+\.\d+/);
    const h = run(['mcp', '--help']);
    expect(h.stdout).toContain('Tools served');
    // The MCP server must not start on its own: one help text only.
    expect(run(['--help']).stdout).not.toContain('astra-mcp-server v');
  });

  it('keeps the MCP server running between calls', async () => {
    const { replies, status } = await callLate(bin, [], dir, noNodeEnv());
    expect(replies).not.toContain('"isError":true');
    expect(status).toBe(0);
  }, 60_000);

  const message = (body: object) => `${JSON.stringify({ jsonrpc: '2.0', ...body })}\n`;
  const newDocument = (name: string) =>
    message({ id: 1, method: 'initialize', params: { protocolVersion: '2025-03-26', capabilities: {}, clientInfo: { name: 'test', version: '1' } } }) +
    message({ method: 'notifications/initialized' }) +
    message({ id: 2, method: 'tools/call', params: { name: 'new_document', arguments: { outPath: path.join(dir, name), template: 'blank' } } });

  it('ends after a message too long to read', () => {
    const r = run(['mcp', '--allowed-dir', dir], `${newDocument('long.docx')}${'x'.repeat(11 * 1024 * 1024)}\n`);
    expect(r.signal).toBeNull();
  }, 90_000);

  it('ends by itself after a command that validates', () => {
    writeFileSync(path.join(dir, 'x.txt'), '');
    const r = run(['validate', path.join(dir, 'a.docx')]);
    expect(r.signal).toBeNull();
    expect(r.status).toBe(0);
  });
});
