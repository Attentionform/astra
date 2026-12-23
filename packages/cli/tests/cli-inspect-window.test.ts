/**
 * `astra inspect` reads a window, a zoom, and the comments and tracked changes, through the same function as MCP `inspect_document`
 * (readDocument), and `--no-legend` leaves out the repeated legend (rows 55 and 56).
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
const json = (args: string[]) => JSON.parse(run(['--json', ...args]).stdout.trim().split('\n').filter((l) => l.startsWith('{')).pop() as string) as Record<string, any>;

describe('astra inspect: window, zoom, review records, legend', () => {
  let dir: string;
  let big: string;
  let reviewed: string;

  beforeAll(() => {
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-cli-inspect-'));
    big = path.join(dir, 'big.docx');
    const md = path.join(dir, 'big.md');
    fs.writeFileSync(md, Array.from({ length: 150 }, (_, i) => `Paragraph number ${i} has some filler words.`).join('\n\n') + '\n');
    expect(run(['create', big, '--from-md', md]).status).toBe(0);

    reviewed = path.join(dir, 'reviewed.docx');
    const md2 = path.join(dir, 'reviewed.md');
    fs.writeFileSync(md2, 'Acme pays the fee.\n\nSecond clause.\n');
    expect(run(['create', reviewed, '--from-md', md2]).status).toBe(0);
    const id = (json(['search', reviewed, 'Acme']).matches as Array<{ nodeId?: string; id?: string }>)[0];
    const target = id.nodeId ?? id.id;
    const ops = path.join(dir, 'ops.json');
    fs.writeFileSync(
      ops,
      JSON.stringify([
        { action: 'replace', target, find: 'Acme', text: 'Globex', trackChanges: true, author: 'Rev' },
        { action: 'comment', operation: 'insert', target, text: 'Check the name', author: 'Rev' },
      ]),
    );
    expect(run(['batch', reviewed, ops]).status).toBe(0);
  });
  afterAll(() => fs.rmSync(dir, { recursive: true, force: true }));

  it('pages with --offset and --limit and says where the next page starts', () => {
    const first = json(['inspect', big, '--offset', '0', '--limit', '10']);
    expect(first.window).toMatchObject({ offset: 0, returnedNodes: 10, hasMore: true, nextOffset: 10 });
    const second = json(['inspect', big, '--offset', String(first.window.nextOffset), '--limit', '10']);
    expect(second.window.offset).toBe(10);
    expect(second.toon).not.toBe(first.toon);
    const human = run(['inspect', big, '--offset', '140', '--limit', '50', '--no-legend']);
    expect(human.stdout).toMatch(/window: offset=140 returned=\d+ of \d+ hasMore=false nextOffset=null/);
    expect(run(['inspect', big, '--offset', '9999']).stderr).toMatch(/offset 9999 is beyond/);
  });

  it('zooms with --around, in CLI words when the id is wrong', () => {
    const hit = (json(['search', big, 'number 77']).matches as Array<{ nodeId?: string; id?: string }>)[0];
    const id = hit.nodeId ?? hit.id;
    const zoom = run(['inspect', big, '--around', String(id), '--window', '1', '--no-legend']);
    expect(zoom.status).toBe(0);
    expect(zoom.stdout).toContain('number 77');
    expect(zoom.stdout).toContain('number 76');
    expect(zoom.stdout).not.toContain('number 70');
    const bad = run(['inspect', big, '--around', 'no-such-id']);
    expect(bad.status).not.toBe(0);
    expect(bad.stderr).toContain('--around <id>');
    expect(bad.stderr).not.toContain('{aroundNode');
    const both = run(['inspect', big, '--around', 'x', '--offset', '1']);
    expect(both.status).toBe(2);
    expect(both.stderr).toMatch(/mutually exclusive/);
  });

  it('--max-tokens cuts on a whole row and says so', () => {
    const cut = json(['inspect', big, '--max-tokens', '250']);
    expect(cut.window.truncated).toBe(true);
    expect(cut.window.returnedNodes).toBeLessThan(50);
    expect(cut.window.remedy).toContain('--max-tokens');
  });

  it('--include lists the comments and the tracked changes, and one record by id', () => {
    const human = run(['inspect', reviewed, '--include', 'comments,revisions', '--no-legend']);
    expect(human.stdout).toMatch(/comments: 1 of 1/);
    expect(human.stdout).toContain('Check the name');
    expect(human.stdout).toMatch(/revisions: 2/);
    expect(human.stdout).toMatch(/#1 del Rev: Acme/);
    const data = json(['inspect', reviewed, '--include', 'comments,revisions']);
    expect(data.comments.total).toBe(1);
    expect(data.revisions.revisions).toHaveLength(2);
    const one = run(['inspect', reviewed, '--include', 'revisions', '--revision', '2', '--no-legend']);
    expect(one.stdout).toMatch(/revisions: 1/);
    expect(one.stdout).toMatch(/#2 ins Rev: Globex/);
    expect(run(['inspect', reviewed, '--include', 'comments', '--comment', '99']).stderr).toContain('Comment 99 was not found');
    expect(run(['inspect', reviewed, '--revision', '1']).stderr).toMatch(/needs --include revisions/);
    expect(run(['inspect', reviewed, '--include', 'notes']).stderr).toMatch(/unknown kind/);
  });

  it('--no-legend leaves out the Flags, Escapes and Units lines, and nothing else changes', () => {
    const withLegend = run(['inspect', reviewed]);
    const without = run(['inspect', reviewed, '--no-legend']);
    expect(withLegend.stdout).toMatch(/^Flags:/m);
    expect(without.stdout).not.toMatch(/^Flags:|^Escapes:|^\s*Units:/m);
    const strip = (s: string) => s.split('\n').filter((l) => !/^Flags:|^Escapes:|^\s*Units:/.test(l)).join('\n');
    expect(strip(withLegend.stdout)).toBe(without.stdout);
  });

  it('says a lower tier leaves detail out, and says nothing of the kind for --fidelity full', () => {
    expect(run(['inspect', reviewed, '--fidelity', 'compact']).stderr).toContain('fidelity: lossy tier: compact');
    const full = run(['inspect', reviewed, '--fidelity', 'full', '--section', 'sec_root']);
    expect(full.status).toBe(0);
    expect(full.stderr).toBe('');
    expect(full.stdout).not.toContain('lossy');
    expect(full.stdout).toContain('Detail');
    expect(json(['inspect', reviewed, '--fidelity', 'full', '--section', 'sec_root']).fidelity).toBe('full');
  });

  it('refuses --wrap with a window', () => {
    expect(run(['inspect', big, '--limit', '5', '--wrap']).status).toBe(2);
  });
});
