/** `astra skill install | list | print`: the skill ships inside the program, with its version (row 61). */
import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import { spawnSync } from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';

const CLI_JS = path.resolve(__dirname, '../dist/cli.js');
const VERSION = JSON.parse(fs.readFileSync(path.resolve(__dirname, '../package.json'), 'utf8')).version as string;

describe('astra skill', () => {
  let home: string;
  let cwd: string;
  const run = (args: string[]) => {
    const res = spawnSync(process.execPath, [CLI_JS, ...args], { encoding: 'utf8', cwd, env: { ...process.env, HOME: home, USERPROFILE: home, XDG_CONFIG_HOME: path.join(home, '.config') } });
    return { status: res.status ?? 99, stdout: res.stdout ?? '', stderr: res.stderr ?? '' };
  };
  beforeEach(() => {
    home = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-skill-home-'));
    cwd = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-skill-cwd-'));
  });
  afterEach(() => {
    fs.rmSync(home, { recursive: true, force: true });
    fs.rmSync(cwd, { recursive: true, force: true });
  });

  it('installs into the folder of each agent, with the version of the program in SKILL.md', () => {
    const r = run(['--json', 'skill', 'install', '--agent', 'all']);
    expect(r.status).toBe(0);
    const out = JSON.parse(r.stdout.trim().split('\n').pop() as string) as { results: Array<{ agent: string; dir: string; action: string }> };
    expect(out.results.map((x) => x.agent).sort()).toEqual(['antigravity', 'claude', 'codex', 'gemini', 'opencode']);
    const expected: Record<string, string[]> = {
      claude: ['.claude', 'skills'],
      codex: ['.agents', 'skills'],
      gemini: ['.gemini', 'skills'],
      opencode: ['.config', 'opencode', 'skills'],
      antigravity: ['.gemini', 'config', 'skills'],
    };
    for (const [agent, parts] of Object.entries(expected)) {
      const skill = path.join(home, ...parts, 'astra', 'SKILL.md');
      expect(fs.existsSync(skill), agent).toBe(true);
      const text = fs.readFileSync(skill, 'utf8');
      expect(text).toContain(`astra-version: "${VERSION}"`);
      expect(text).not.toContain('{{astraVersion}}');
      expect(fs.existsSync(path.join(home, ...parts, 'astra', 'references', 'operations', 'table.md'))).toBe(true);
    }
  });

  it('installs into the project folder with --scope project, and into any folder with --dir', () => {
    expect(run(['skill', 'install', '--agent', 'claude', '--scope', 'project']).status).toBe(0);
    expect(fs.existsSync(path.join(cwd, '.claude', 'skills', 'astra', 'SKILL.md'))).toBe(true);
    const other = path.join(cwd, 'my-skills');
    expect(run(['skill', 'install', '--dir', other]).status).toBe(0);
    expect(fs.existsSync(path.join(other, 'astra', 'references', 'review.md'))).toBe(true);
  });

  it('leaves the same version alone, replaces an older one, and refuses a folder it did not make', () => {
    const dir = path.join(home, '.claude', 'skills', 'astra');
    expect(run(['skill', 'install', '--agent', 'claude']).stdout).toMatch(/installed/);
    fs.writeFileSync(path.join(dir, 'references', 'stale.md'), 'left over');
    expect(run(['skill', 'install', '--agent', 'claude']).stdout).toMatch(/unchanged/);
    expect(fs.existsSync(path.join(dir, 'references', 'stale.md'))).toBe(true);
    const md = path.join(dir, 'SKILL.md');
    fs.writeFileSync(md, fs.readFileSync(md, 'utf8').replace(`astra-version: "${VERSION}"`, 'astra-version: "0.0.1"'));
    const update = run(['skill', 'install', '--agent', 'claude']);
    expect(update.stdout).toMatch(new RegExp(`updated .*\\(was 0\\.0\\.1, now ${VERSION.replace(/\./g, '\\.')}\\)`));
    expect(fs.existsSync(path.join(dir, 'references', 'stale.md'))).toBe(false);

    const foreign = path.join(home, '.gemini', 'skills', 'astra');
    fs.mkdirSync(foreign, { recursive: true });
    fs.writeFileSync(path.join(foreign, 'SKILL.md'), '# my own skill\n');
    const refused = run(['skill', 'install', '--agent', 'gemini']);
    expect(refused.status).toBe(1);
    expect(refused.stdout + refused.stderr).toMatch(/not made by/);
    expect(fs.readFileSync(path.join(foreign, 'SKILL.md'), 'utf8')).toBe('# my own skill\n');
    expect(run(['skill', 'install', '--agent', 'gemini', '--force']).status).toBe(0);
    expect(fs.readFileSync(path.join(foreign, 'SKILL.md'), 'utf8')).toContain('name: astra');
  });

  it('refuses a missing or unknown agent, lists the agents, and prints a file of the skill', () => {
    expect(run(['skill', 'install']).status).toBe(2);
    expect(run(['skill', 'install', '--agent', 'nope']).stderr).toMatch(/unknown agent "nope"/);
    expect(run(['skill', 'install', '--agent', 'claude', '--scope', 'galaxy']).status).toBe(2);
    expect(run(['skill']).status).toBe(2);
    const list = run(['skill', 'list']);
    expect(list.stdout).toMatch(/claude .*\.claude/);
    const printed = run(['skill', 'print']);
    expect(printed.stdout).toContain(`astra-version: "${VERSION}"`);
    expect(run(['skill', 'print', 'references/review.md']).stdout).toMatch(/^# Tracked changes and comments/);
    expect(run(['skill', 'print', 'references/none.md']).status).toBe(2);
  });
});
