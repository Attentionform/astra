/**
 * An `--allowed-dir` that is not a folder is a mistake in the command: every command that takes one says so and exits 2, before it
 * reads or writes anything. Runs the built program, as `mcp` is a server that must not start.
 */
import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { spawnSync } from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { composeDocument, DocxParser } from '@attentionform/astra-engine';

const CLI_JS = path.resolve(__dirname, '../dist/cli.js');
let dir: string;
const run = (args: string[]) => {
  const res = spawnSync(process.execPath, [CLI_JS, ...args], { cwd: dir, encoding: 'utf8', input: '', timeout: 60_000, env: { ...process.env, HOME: dir } });
  return { status: res.status ?? 99, stdout: res.stdout ?? '', stderr: res.stderr ?? '' };
};

beforeAll(() => {
  dir = fs.realpathSync.native(fs.mkdtempSync(path.join(os.tmpdir(), 'astra-allowed-dir-')));
  fs.writeFileSync(path.join(dir, 'a.docx'), DocxParser.createNewDocument('blank').rezip());
  fs.writeFileSync(path.join(dir, 'm.md'), '# T\n\nBody.\n');
  fs.writeFileSync(path.join(dir, 'ops.json'), JSON.stringify([{ action: 'insert', type: 'paragraph', text: 'x', anchor: 'end' }]));
  fs.writeFileSync(path.join(dir, 'plain-file'), '');
});
afterAll(() => fs.rmSync(dir, { recursive: true, force: true }));

const COMMANDS: Array<[string, string[]]> = [
  ['create', ['create', 'new.docx']],
  ['create --from-md', ['create', 'new.docx', '--from-md', 'm.md']],
  ['import', ['import', 'm.md', '-o', 'new.docx']],
  ['compose', ['compose', 'a.docx', 'm.md']],
  ['batch', ['batch', 'a.docx', 'ops.json']],
  ['session open', ['session', 'open', 'a.docx']],
  ['mcp', ['mcp']],
  ['mcp add', ['mcp', 'add', 'cursor']],
  ['setup', ['setup', '--assistants', 'cursor']],
];

describe('--allowed-dir that is not a folder', () => {
  it.each(COMMANDS)('%s: exit 2, no line number, nothing written', (_name, argv) => {
    // The server starts without a folder that is gone (tests/unit/setup-keeps.test.ts); a file is still a mistake.
    for (const bad of _name === 'mcp' ? ['plain-file'] : ['nowhere', 'plain-file']) {
      fs.rmSync(path.join(dir, 'new.docx'), { force: true });
      const before = fs.readFileSync(path.join(dir, 'a.docx'));
      const r = run([...argv, '--allowed-dir', bad]);
      expect(r.status, r.stderr).toBe(2);
      expect(r.stderr).toContain('--allowed-dir');
      expect(r.stderr).toContain('is not a folder');
      expect(r.stderr).not.toMatch(/line \d/);
      expect(fs.existsSync(path.join(dir, 'new.docx'))).toBe(false);
      expect(fs.readFileSync(path.join(dir, 'a.docx')).equals(before)).toBe(true);
    }
  });

  it('is E_USAGE with --json', () => {
    const r = run(['--json', 'compose', 'a.docx', 'm.md', '--allowed-dir', 'nowhere']);
    expect(r.status).toBe(2);
    expect(JSON.parse(r.stdout)).toMatchObject({ ok: false, code: 'E_USAGE' });
  });

  it('has no line number where a library or a tool takes the folder either', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const error = await composeDocument(parser, '![a](pic.png)\n', { allowedDir: path.join(dir, 'nowhere') }).then(
      () => undefined,
      (e: unknown) => e as Error
    );
    expect(error?.message).toContain('allowed directory does not exist');
    expect(error?.message).not.toMatch(/line \d/);
  });
});
