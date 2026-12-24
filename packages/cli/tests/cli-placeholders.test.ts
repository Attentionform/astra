/**
 * `create --from-md`, `import` and `compose` list the placeholders that the Markdown left (`placeholdersRemaining` in the JSON, one NOTE line on
 * stderr). The targets are read from the written file, so each one works with `batch` on that file, even when the Markdown added a table before
 * a template table and the tables were numbered again on reading.
 */
import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { spawnSync } from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';

const CLI_JS = path.resolve(__dirname, '../dist/cli.js');
const run = (args: string[]) => {
  const res = spawnSync(process.execPath, [CLI_JS, ...args], { encoding: 'utf8' });
  return { status: res.status ?? 99, stdout: res.stdout ?? '', stderr: res.stderr ?? '' };
};
type Placeholder = { text: string; target?: string; kind: string; part: string };
const lastJson = (stdout: string) => JSON.parse(stdout.trim().split('\n').filter((l) => l.startsWith('{')).pop() as string) as Record<string, unknown>;

describe('placeholders left after a CLI compose', () => {
  let dir: string;
  beforeAll(() => {
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-cli-placeholders-'));
    // A table in the Markdown lands before the signature table of the proposal template.
    fs.writeFileSync(path.join(dir, 'p.md'), '# Office move\n\nWe propose a move.\n\n| Phase | Date |\n|---|---|\n| Plan | May |\n');
  });
  afterAll(() => fs.rmSync(dir, { recursive: true, force: true }));

  it('create --from-md lists them with targets that batch takes on the written file, and says so on stderr', () => {
    const out = path.join(dir, 'proposal.docx');
    const r = run(['--json', 'create', out, '--template', 'proposal', '--from-md', path.join(dir, 'p.md')]);
    expect(r.status).toBe(0);
    expect(r.stderr).toMatch(/NOTE: \d+ placeholders are left to fill: /);
    const list = lastJson(r.stdout).placeholdersRemaining as Placeholder[];
    const signatureName = list.find((p) => p.text === '[Name]' && p.kind === 'cell')!;
    expect(signatureName.target).toMatch(/^t_[0-9A-F]{8}:r2c1:p1$/);
    fs.writeFileSync(path.join(dir, 'ops.json'), JSON.stringify([{ action: 'replace', target: signatureName.target, find: '[Name]', text: 'Ada Park' }]));
    expect(run(['--json', 'batch', out, path.join(dir, 'ops.json')]).status).toBe(0);
    const search = lastJson(run(['--json', 'search', out, 'Ada Park']).stdout) as { total: number; matches: Array<{ cell?: string }> };
    expect(search.total).toBe(1);
    expect(search.matches[0]!.cell).toBe(signatureName.target);
  });

  it('import and compose list them too; a plain document has none and no NOTE', () => {
    const imported = path.join(dir, 'imported.docx');
    const r = run(['--json', 'import', path.join(dir, 'p.md'), '-o', imported, '--template', 'report']);
    expect(r.status).toBe(0);
    expect((lastJson(r.stdout).placeholdersRemaining as Placeholder[]).map((p) => p.text)).toContain('[Client or audience]');
    fs.writeFileSync(path.join(dir, 'more.md'), 'More text.\n');
    const composed = run(['--json', 'compose', imported, path.join(dir, 'more.md')]);
    expect((lastJson(composed.stdout).placeholdersRemaining as Placeholder[]).map((p) => p.text)).toContain('[Client or audience]');

    const plain = path.join(dir, 'plain.docx');
    const p = run(['--json', 'create', plain, '--from-md', path.join(dir, 'more.md')]);
    expect(lastJson(p.stdout).placeholdersRemaining).toBeUndefined();
    expect(p.stderr).not.toMatch(/placeholder/);
  });
});
