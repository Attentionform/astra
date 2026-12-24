/** Flags that the parity test (tests/unit/cli-mcp-parity.test.ts) needed: `history --limit/--offset` and `visual --dpi/--jpeg-quality` (row 58). */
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

describe('history window and page-image flags', () => {
  let dir: string;
  let doc: string;
  beforeAll(() => {
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-cli-parity-'));
    doc = path.join(dir, 'doc.docx');
    fs.writeFileSync(path.join(dir, 'seed.md'), 'Seed paragraph.\n');
    expect(run(['create', doc, '--from-md', path.join(dir, 'seed.md')]).status).toBe(0);
    expect(run(['history', doc, '--init']).status).toBe(0);
    for (let i = 1; i <= 4; i++) expect(run(['compose', doc, '-'], `Note ${i}.\n`).status).toBe(0);
  });
  afterAll(() => fs.rmSync(dir, { recursive: true, force: true }));

  it('history lists a window of the commits and says where the next one starts', () => {
    const all = JSON.parse(run(['--json', 'history', doc]).stdout.trim().split('\n').pop() as string) as { totalCommits: number; history: Array<{ commitId: string }>; nextOffset?: number };
    expect(all.totalCommits).toBe(5);
    expect(all.history).toHaveLength(5);
    expect(all.nextOffset).toBeUndefined();
    const page = JSON.parse(run(['--json', 'history', doc, '--limit', '2']).stdout.trim().split('\n').pop() as string) as typeof all;
    expect(page.history.map((c) => c.commitId)).toEqual(all.history.slice(0, 2).map((c) => c.commitId));
    expect(page.nextOffset).toBe(2);
    const last = JSON.parse(run(['--json', 'history', doc, '--limit=2', '--offset=4']).stdout.trim().split('\n').pop() as string) as typeof all;
    expect(last.history.map((c) => c.commitId)).toEqual([all.history[4].commitId]);
    expect(last.nextOffset).toBeUndefined();
    expect(run(['history', doc, '--limit', '2']).stdout).toMatch(/showing 2 from 0 \(next --offset 2\)/);
  });

  it('history refuses a limit or offset that is out of range', () => {
    expect(run(['history', doc, '--limit', '0']).stderr).toMatch(/--limit must be an integer from 1 to 100/);
    expect(run(['history', doc, '--limit', '101']).status).toBe(2);
    expect(run(['history', doc, '--offset', '-1']).stderr).toMatch(/--offset must be an integer >= 0/);
  });

  it('visual and inspect --visual refuse a dpi or a jpeg quality out of range, before any render', () => {
    const png = path.join(dir, 'x.png');
    expect(run(['visual', doc, '--out', png, '--dpi', '10']).stderr).toMatch(/--dpi requires an integer from 72 to 300/);
    expect(run(['visual', doc, '--out', png, '--jpeg-quality=101']).stderr).toMatch(/--jpeg-quality requires an integer from 1 to 100/);
    expect(run(['inspect', doc, '--visual', '--dpi', 'abc']).status).toBe(2);
    expect(fs.existsSync(png)).toBe(false);
  });
});
