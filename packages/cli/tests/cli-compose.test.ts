/** `astra compose <docx> <file.md|->` adds Markdown to a document that exists, at an anchor, through the compose function of MCP `compose_document` (row 52). */
import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { spawnSync } from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';

const CLI_JS = path.resolve(__dirname, '../dist/cli.js');
const run = (args: string[], input?: string) => {
  const res = spawnSync(process.execPath, [CLI_JS, ...args], { encoding: 'utf8', input });
  return { status: res.status ?? 99, stdout: res.stdout ?? '', stderr: res.stderr ?? '' };
};
const json = (args: string[], input?: string) => JSON.parse(run(['--json', ...args], input).stdout.trim().split('\n').filter((l) => l.startsWith('{')).pop() as string) as Record<string, unknown>;
/** The text of each node of the document, in order, as `inspect` reports it. */
const texts = (docx: string): string[] =>
  run(['inspect', docx, '--fidelity', 'compact', '--no-legend']).stdout
    .split('\n')
    .filter((l) => / \| \d+ \| /.test(l))
    .map((l) => (l.split(' | ')[5] ?? '').replace(/\s*\|$/, '').trim());

describe('astra compose', () => {
  let dir: string;
  let base: string;
  let findings: string;
  const add = () => path.join(dir, 'add.md');

  beforeAll(() => {
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-cli-compose-'));
    base = path.join(dir, 'base.docx');
    const md = path.join(dir, 'base.md');
    fs.writeFileSync(md, '# Report\n\nIntro paragraph.\n\n## Findings\n\nFirst finding.\n\n## Close\n\nEnd.\n');
    expect(run(['create', base, '--from-md', md]).status).toBe(0);
    findings = (json(['search', base, 'First finding']).matches as Array<{ nodeId?: string; id?: string }>).map((h) => h.nodeId ?? h.id)[0] as string;
    fs.writeFileSync(add(), '### Added detail\n\nA new paragraph between sections.\n');
  });
  afterAll(() => fs.rmSync(dir, { recursive: true, force: true }));

  it('puts the blocks after the anchor and leaves the input alone with --out; the reply names the new nodes by the ids inspect reports', () => {
    const out = path.join(dir, 'out.docx');
    const before = fs.readFileSync(base);
    const r = json(['compose', base, add(), '--anchor', findings, '--out', out]);
    expect(r).toMatchObject({ ok: true, command: 'compose', anchor: findings, position: 'after', valid: true });
    expect(r.appliedCount).toBeGreaterThan(0);
    expect(fs.readFileSync(base).equals(before)).toBe(true);
    expect(texts(out)).toEqual(['Report', 'Intro paragraph.', 'Findings', 'First finding.', 'Added detail', 'A new paragraph between sections.', 'Close', 'End.']);
    const created = r.createdNodeIds as string[];
    expect(created).toHaveLength(2);
    const ids = run(['inspect', out, '--fidelity', 'compact', '--no-legend']).stdout;
    for (const id of created) expect(ids, id).toContain(id);
  });

  it('puts the blocks before an anchor, at start, and reads the Markdown from stdin', () => {
    const out = path.join(dir, 'before.docx');
    expect(run(['compose', base, '-', '--anchor', 'start', '--position', 'before', '--out', out], 'Opening note.\n').status).toBe(0);
    expect(texts(out)[0]).toBe('Opening note.');
    const out2 = path.join(dir, 'before2.docx');
    expect(run(['compose', base, add(), '--anchor', findings, '--position', 'before', '--out', out2]).status).toBe(0);
    expect(texts(out2).slice(2, 6)).toEqual(['Findings', 'Added detail', 'A new paragraph between sections.', 'First finding.']);
  });

  it('appends at the end without an anchor, and edits the file in place, recording the history', () => {
    const work = path.join(dir, 'work.docx');
    fs.copyFileSync(base, work);
    expect(run(['history', work, '--init']).status).toBe(0);
    const r = json(['compose', work, add()]);
    expect(r.ok).toBe(true);
    expect(texts(work).slice(-2)).toEqual(['Added detail', 'A new paragraph between sections.']);
    expect(r.history).toMatchObject({ recorded: true });
    expect(run(['revert', work]).status).toBe(0);
    expect(texts(work)).toEqual(['Report', 'Intro paragraph.', 'Findings', 'First finding.', 'Close', 'End.']);
  });

  it('refuses a bad anchor, a position without an anchor, a missing argument and an unknown flag, and writes nothing', () => {
    const out = path.join(dir, 'never.docx');
    const bad = run(['compose', base, add(), '--anchor', 'NOPE', '--out', out]);
    expect(bad.status).toBe(1);
    expect(bad.stderr).toMatch(/anchor 'NOPE' is not a node of this document/);
    expect(fs.existsSync(out)).toBe(false);
    expect(run(['compose', base, add(), '--position', 'after']).status).toBe(2);
    expect(run(['compose', base]).status).toBe(2);
    expect(run(['compose', base, add(), '--nope']).stderr).toMatch(/unknown flag "--nope"/);
    expect(run(['compose', base, add(), '--anchor', 'start', '--position', 'middle']).stderr).toMatch(/must be before or after/);
    expect(run(['compose', base, path.join(dir, 'missing.md')]).status).not.toBe(0);
  });

  it('puts a table at the anchor and keeps the document valid', () => {
    const md = path.join(dir, 'table.md');
    fs.writeFileSync(md, '| A | B |\n|---|---|\n| 1 | 2 |\n');
    const out = path.join(dir, 'table.docx');
    expect(run(['compose', base, md, '--anchor', findings, '--out', out]).status).toBe(0);
    expect(run(['validate', out]).status).toBe(0);
  });
});
