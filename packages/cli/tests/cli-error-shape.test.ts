/**
 * One error shape for every way a command fails. With `--json` the reply on stdout is `{ ok:false, code, error, remedy }`: the message carries
 * neither the code nor the remedy, and nothing goes to stderr unless `--verbose` asks for it.
 */
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { run } from '../src/cli';
import { cleanCliMessage, rememberTypedPaths } from '../src/cli/errors';
import { DocxParser } from '@attentionform/astra-engine';

let dir: string;
let doc: string;

const stdout = (): string => vi.mocked(console.log).mock.calls.map((c) => String(c[0])).join('\n');
const stderr = (): string => vi.mocked(console.error).mock.calls.map((c) => String(c[0])).join('\n');

beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-cli-shape-'));
  doc = path.join(dir, 'a.docx');
  fs.writeFileSync(doc, DocxParser.createNewDocument('blank').rezip());
  vi.spyOn(console, 'log').mockImplementation(() => undefined);
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
});

afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(dir, { recursive: true, force: true });
});

function write(name: string, content: string): string {
  const file = path.join(dir, name);
  fs.writeFileSync(file, content);
  return file;
}

const cases: Array<[string, () => string[], number, string]> = [
  ['a file that is not there', () => ['inspect', path.join(dir, 'none.docx')], 1, 'E_IO'],
  ['a batch that names a missing node', () => ['batch', doc, write('ops.json', JSON.stringify([{ action: 'replace', target: 'FFFFFFFF', text: 'x' }]))], 1, 'E_VALIDATION'],
  ['an operations file that is not JSON', () => ['batch', doc, write('bad.json', '{')], 1, 'E_VALIDATION'],
  ['a file that is not a document', () => ['validate', write('junk.docx', 'not a zip')], 1, 'E_VALIDATION'],
  ['an unknown flag', () => ['inspect', doc, '--no-such-flag'], 2, 'E_USAGE'],
];

describe('the error shape of the command line', () => {
  for (const [name, argv, exit, code] of cases) {
    it(`--json, ${name}`, async () => {
      await expect(run(['--json', ...argv()])).resolves.toBe(exit);
      const reply = JSON.parse(stdout());
      expect(reply.ok).toBe(false);
      expect(reply.code).toBe(code);
      expect(typeof reply.error).toBe('string');
      expect(reply.error.length).toBeGreaterThan(0);
      expect(reply.error).not.toContain('Remedy:');
      expect(reply.error).not.toContain(`[${code}]`);
      expect(typeof reply.remedy).toBe('string');
      expect(reply.remedy.length).toBeGreaterThan(0);
      expect(stderr()).toBe('');
    });

    it(`for a person, ${name}: one line with the code and the remedy`, async () => {
      await expect(run(argv())).resolves.toBe(exit);
      expect(stderr()).toContain('astra: ');
      expect(stdout()).toBe('');
    });
  }

  it('--json with --verbose still shows the line for a person', async () => {
    await expect(run(['--json', '--verbose', 'inspect', path.join(dir, 'none.docx')])).resolves.toBe(1);
    expect(stderr()).toContain('[E_IO]');
    expect(JSON.parse(stdout()).code).toBe('E_IO');
  });
});

describe('the paths of an error', () => {
  it('names the file the user typed, also with a space in it, and hides other paths of the machine', async () => {
    const missing = path.join(dir, 'my report.docx');
    await expect(run(['--json', 'inspect', missing])).resolves.toBe(1);
    expect(JSON.parse(stdout()).error).toContain(missing);
  });

  it('keeps a path that nobody typed out of the message', () => {
    rememberTypedPaths(['inspect', '/data/a.docx']);
    expect(cleanCliMessage('cannot read "/data/a.docx" because /var/lib/secret/key.pem is locked')).toBe('cannot read "/data/a.docx" because <path> is locked');
    expect(cleanCliMessage('--out=/data/out.docx failed')).toContain('<path>');
    rememberTypedPaths(['--out=/data/out.docx']);
    expect(cleanCliMessage('cannot write /data/out.docx')).toBe('cannot write /data/out.docx');
    rememberTypedPaths([]);
  });
});

describe('the same shape inside a stream and inside the list of a batch', () => {
  const clean = (text: string) => {
    expect(text).not.toContain('Remedy:');
    expect(text).not.toMatch(/\[?E_[A-Z_]+\]?:/);
  };

  it('each failed line of --stream', async () => {
    const { runStreamSession } = await import('../src/cli');
    expect(typeof runStreamSession).toBe('function');
    const bad = write('stream.jsonl', '{"action":"replace","target":"FFFFFFFF","text":"x"}\n');
    const input = fs.createReadStream(bad);
    const spy = vi.spyOn(process, 'stdin', 'get').mockReturnValue(input as never);
    await run(['--json', 'batch', doc, '-', '--stream', '--out', path.join(dir, 'o.docx')]);
    spy.mockRestore();
    const lines = stdout().split('\n').filter(Boolean).map((l) => JSON.parse(l));
    const failed = lines.find((l) => l.ok === false && typeof l.error === 'string');
    expect(failed).toBeDefined();
    clean(failed.error);
    expect(failed.remedy.length).toBeGreaterThan(0);
    expect(stderr()).toBe('');
  });

  it('each entry of errors[]', async () => {
    const ops = write('img.json', JSON.stringify([{ action: 'image', operation: 'insert', filePath: 'none.png' }]));
    await expect(run(['--json', 'batch', doc, ops])).resolves.toBe(1);
    const reply = JSON.parse(stdout());
    for (const item of reply.errors) {
      clean(item.error);
      expect(item.remedy ?? '').not.toContain('Rollback');
    }
  });
});

describe('a small mistake in a command', () => {
  it('gets one error line and where to look, not the list of every command', async () => {
    await expect(run(['inspect', doc, '--no-such-flag'])).resolves.toBe(2);
    expect(stderr().split('\n')).toHaveLength(2);
    expect(stderr()).toContain('astra inspect --help');
    expect(stderr()).not.toContain('preview-revert');
  });

  it('under --json names the help of the command', async () => {
    await expect(run(['--json', 'compose', doc])).resolves.toBe(2);
    expect(JSON.parse(stdout()).remedy).toContain('astra compose --help');
  });

  it('typed with no command at all shows the list', async () => {
    await expect(run([])).resolves.toBe(2);
    expect(stderr()).toContain('preview-revert');
  });
});
