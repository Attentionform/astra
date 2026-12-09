import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

/**
 * Every command returns to the shell by itself. A command that validates leaves a validator process behind, and a program that waits for it never
 * exits (seen in a trial of a single-file binary). Each command runs with a time limit; a command that hangs is killed and the test fails.
 *
 * `ASTRA_BIN` names another build to run (a single-file binary); the default is the built Node CLI.
 */
const REPO = path.resolve(__dirname, '..', '..', '..');
const BIN = process.env.ASTRA_BIN;
const CLI_JS = path.join(REPO, 'packages', 'cli', 'dist', 'cli.js');
const LIMIT_MS = 60_000;

function run(args: string[], cwd: string) {
  const [program, prefix] = BIN ? [BIN, []] : [process.execPath, [CLI_JS]];
  const started = Date.now();
  const r = spawnSync(program, [...prefix, ...args], { cwd, encoding: 'utf8', timeout: LIMIT_MS, killSignal: 'SIGKILL' });
  return { status: r.status, signal: r.signal, error: r.error, ms: Date.now() - started, out: `${r.stdout}\n${r.stderr}` };
}

describe('every command exits', () => {
  let dir: string;
  beforeAll(() => {
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-exit-'));
    fs.writeFileSync(path.join(dir, 'seed.md'), '# Title\n\nFirst paragraph.\n\n| A | B |\n|---|---|\n| 1 | 2 |\n');
    expect(run(['create', 'seed.docx', '--from-md', 'seed.md'], dir).status).toBe(0);
    fs.writeFileSync(path.join(dir, 'ops.json'), JSON.stringify({ operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', text: 'More' }] }));
  });
  afterAll(() => fs.rmSync(dir, { recursive: true, force: true }));

  const commands: Array<[string, string[]]> = [
    ['--version', ['--version']],
    ['--help', ['--help']],
    ['inspect', ['inspect', 'seed.docx']],
    ['validate', ['validate', 'seed.docx']],
    ['validate --json', ['--json', 'validate', 'seed.docx']],
    ['search', ['search', 'seed.docx', 'First']],
    ['stats', ['stats', 'seed.docx']],
    ['batch', ['batch', 'seed.docx', 'ops.json', '--out', 'edited.docx', '--force']],
    ['batch --schema', ['batch', '--schema']],
    ['export html', ['export', 'seed.docx', '--format', 'html', '-o', 'out.html', '--force']],
    ['export markdown', ['export', 'seed.docx', '--format', 'markdown', '-o', 'out.md', '--force']],
    ['normalize', ['normalize', 'seed.docx', '--dry-run']],
    ['sanitize', ['sanitize', 'seed.docx', 'clean.docx', '--force']],
    ['import', ['import', 'seed.md', '-o', 'imported.docx', '--force']],
    ['create', ['create', 'new.docx', '--force']],
    ['history', ['history', 'seed.docx']],
    // A history sidecar is created, edited, reverted and redone in turn, so every history command runs against a real one.
    ['history setup: create', ['create', 'hist.docx', '--from-md', 'seed.md', '--force']],
    ['history --init', ['history', 'hist.docx', '--init']],
    ['history edit', ['batch', 'hist.docx', 'ops.json', '--out', 'hist.docx', '--force']],
    ['history after init', ['history', 'hist.docx']],
    ['preview-revert', ['preview-revert', 'hist.docx']],
    ['revert', ['revert', 'hist.docx']],
    ['redo', ['redo', 'hist.docx']],
    ['visual', ['visual', 'seed.docx', '--out', 'page.png', '--force']],
    ['a command that fails', ['validate', 'missing.docx']],
  ];

  it.each(commands)('%s', (_name, args) => {
    const r = run(args, dir);
    expect(r.signal, `${args.join(' ')} did not exit within ${LIMIT_MS} ms\n${r.out}`).toBeNull();
    expect(r.error, String(r.error)).toBeUndefined();
    expect(r.status).not.toBeNull();
  }, LIMIT_MS + 30_000);
});
