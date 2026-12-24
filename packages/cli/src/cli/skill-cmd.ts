import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { CLI_NAME, CLI_VERSION, EXIT_OK, type GlobalOpts, print, printJson } from './output';
import { failWithCode } from './errors';
import { hasHelpFlag, printCommandHelp, usage } from './usage';
import { SKILL_FILES } from './skill-bundle.generated';

/** The name of the skill folder, and the marker that says an `astra` folder was made by this command. */
export const SKILL_NAME = 'astra';
const STAMP = /^ {2}astra-version: "([^"]*)"$/m;

/**
 * The agents that read a skill folder, and where. Each location was read from the agent's own documentation (December 2026):
 * Claude Code `~/.claude/skills`, Codex `~/.agents/skills` (its repository folder is `.agents/skills`), Gemini CLI `~/.gemini/skills`,
 * opencode `~/.config/opencode/skills`, Antigravity `~/.gemini/config/skills` (shared by its app and its command line).
 */
export const SKILL_AGENTS: Record<string, { label: string; user: string[]; project: string[] }> = {
  claude: { label: 'Claude Code', user: ['.claude', 'skills'], project: ['.claude', 'skills'] },
  codex: { label: 'OpenAI Codex', user: ['.agents', 'skills'], project: ['.agents', 'skills'] },
  gemini: { label: 'Gemini CLI', user: ['.gemini', 'skills'], project: ['.gemini', 'skills'] },
  opencode: { label: 'opencode', user: ['.config', 'opencode', 'skills'], project: ['.opencode', 'skills'] },
  antigravity: { label: 'Antigravity', user: ['.gemini', 'config', 'skills'], project: ['.agents', 'skills'] },
  cursor: { label: 'Cursor', user: ['.cursor', 'skills'], project: ['.cursor', 'skills'] },
  vscode: { label: 'VS Code', user: ['.copilot', 'skills'], project: ['.github', 'skills'] },
};

/** Agents that also read the skill folder of another agent: with that one set up, a copy of their own would list the skill twice. */
const ALSO_READS: Record<string, string[]> = { cursor: ['claude', 'codex'], vscode: ['codex'] };

/** The other agents whose skill folder an agent reads. It looks in the usual place, so a folder that a variable moved is not seen by it. */
const alsoReads = (agent: string, vars: NodeJS.ProcessEnv, home: string): string[] => (ALSO_READS[agent] ?? []).filter((other) => movedFolder(other, vars, home) === undefined);

/** The agents of a list that need a copy of their own. `present` are those that have one already. */
export function skillTargets(agents: readonly string[], present: readonly string[] = [], vars: NodeJS.ProcessEnv = {}, home = os.homedir()): string[] {
  return agents.filter((agent) => !alsoReads(agent, vars, home).some((other) => agents.includes(other) || present.includes(other)));
}

/** The text of a skill file, with the version of this program in the stamp. */
export function skillFileText(rel: string): string {
  return (SKILL_FILES[rel] ?? '').replace('{{astraVersion}}', CLI_VERSION);
}

/** The settings folder of an agent, when a variable moves it. The agent reads its skills from there too. */
function movedFolder(agent: string, vars: NodeJS.ProcessEnv, home: string): string | undefined {
  const [named, usual] =
    agent === 'claude' ? [vars.CLAUDE_CONFIG_DIR, '.claude']
    : agent === 'vscode' ? [vars.COPILOT_HOME, '.copilot']
    : agent === 'opencode' && vars.XDG_CONFIG_HOME ? [path.join(vars.XDG_CONFIG_HOME, 'opencode'), path.join('.config', 'opencode')]
    : [undefined, ''];
  // A variable that names the usual folder moves nothing.
  return named && path.resolve(named) !== path.resolve(home, usual!) ? named : undefined;
}

export function skillRoot(agent: string, scope: 'user' | 'project', cwd = process.cwd(), home = os.homedir(), vars: NodeJS.ProcessEnv = process.env): string {
  const spec = SKILL_AGENTS[agent];
  const moved = movedFolder(agent, vars, home);
  if (scope === 'user' && moved) return path.join(moved, 'skills');
  return path.join(scope === 'user' ? home : cwd, ...(scope === 'user' ? spec.user : spec.project));
}

export interface Installed {
  agent: string;
  dir: string;
  action: 'installed' | 'updated' | 'unchanged';
  from?: string;
}

export function installInto(agent: string, root: string, force: boolean): Installed | { error: string; remedy: string } {
  const dir = path.join(root, SKILL_NAME);
  const skillMd = path.join(dir, 'SKILL.md');
  let action: Installed['action'] = 'installed';
  let from: string | undefined;
  if (fs.existsSync(dir)) {
    const existing = fs.existsSync(skillMd) ? fs.readFileSync(skillMd, 'utf8') : '';
    const stamp = STAMP.exec(existing);
    if (!stamp && !force) {
      return { error: `"${dir}" exists and was not made by \`${CLI_NAME} skill install\``, remedy: 'move it, choose another folder with --dir, or pass --force to replace it' };
    }
    from = stamp?.[1];
    action = from === CLI_VERSION && !force ? 'unchanged' : 'updated';
    if (action === 'updated') fs.rmSync(dir, { recursive: true, force: true });
  }
  if (action !== 'unchanged') {
    for (const rel of Object.keys(SKILL_FILES)) {
      const target = path.join(dir, ...rel.split('/'));
      fs.mkdirSync(path.dirname(target), { recursive: true });
      fs.writeFileSync(target, skillFileText(rel), 'utf8');
    }
  }
  return { agent, dir, action, ...(from !== undefined ? { from } : {}) };
}

/** Whether this program's skill is in the folder of an agent. */
export function hasSkill(agent: string, home = os.homedir(), vars: NodeJS.ProcessEnv = process.env): boolean {
  const skillMd = path.join(skillRoot(agent, 'user', process.cwd(), home, vars), SKILL_NAME, 'SKILL.md');
  return fs.existsSync(skillMd) && STAMP.test(fs.readFileSync(skillMd, 'utf8'));
}

/** Takes out the copies that are a second listing of the skill, now that the agents also read another copy. */
export function removeSecondCopies(home: string, vars: NodeJS.ProcessEnv): string[] {
  return Object.keys(ALSO_READS).flatMap((agent) => {
    if (!alsoReads(agent, vars, home).some((other) => hasSkill(other, home, vars))) return [];
    const dir = removeSkill(agent, home, vars);
    return dir ? [dir] : [];
  });
}

/** Takes out the skill folder of an agent, when this command made it. Returns the folder that was removed, or null. */
export function removeSkill(agent: string, home = os.homedir(), vars: NodeJS.ProcessEnv = process.env): string | null {
  const dir = path.join(skillRoot(agent, 'user', process.cwd(), home, vars), SKILL_NAME);
  const skillMd = path.join(dir, 'SKILL.md');
  if (!fs.existsSync(skillMd) || !STAMP.test(fs.readFileSync(skillMd, 'utf8'))) return null;
  // Its own files only: what a person put into the folder stays, and the folder with it.
  for (const rel of Object.keys(SKILL_FILES)) fs.rmSync(path.join(dir, ...rel.split('/')), { force: true });
  const folders = [...new Set(Object.keys(SKILL_FILES).map((rel) => path.dirname(path.join(dir, ...rel.split('/')))))].concat(dir);
  for (const folder of folders.sort((a, b) => b.length - a.length)) {
    if (fs.existsSync(folder) && fs.readdirSync(folder).length === 0) fs.rmdirSync(folder);
  }
  return dir;
}

/** `astra skill install | list | print`. */
export async function cmdSkill(out: GlobalOpts, args: string[]): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'skill');
  const [sub, ...rest] = args;
  if (sub === 'list') {
    const rows = Object.entries(SKILL_AGENTS).map(([agent, spec]) => ({
      agent,
      label: spec.label,
      user: skillRoot(agent, 'user'),
      project: skillRoot(agent, 'project'),
      installed: fs.existsSync(path.join(skillRoot(agent, 'user'), SKILL_NAME, 'SKILL.md')),
    }));
    for (const r of rows) print(out, `${r.agent.padEnd(12)} ${r.label.padEnd(13)} user: ${r.user}${r.installed ? '  (installed)' : ''}\n${' '.repeat(26)}project: ${r.project}`);
    printJson(out, { ok: true, command: 'skill', version: CLI_VERSION, agents: rows });
    return EXIT_OK;
  }
  if (sub === 'print') {
    const rel = rest[0] ?? 'SKILL.md';
    if (!(rel in SKILL_FILES)) return usage(out, `skill print: no file "${rel}" in the skill. The files are: ${Object.keys(SKILL_FILES).join(', ')}`);
    if (out.json) printJson(out, { ok: true, command: 'skill', file: rel, content: skillFileText(rel) });
    else process.stdout.write(skillFileText(rel));
    return EXIT_OK;
  }
  if (sub !== 'install') return usage(out, 'skill needs a subcommand: install, list or print');

  let agentsRaw: string | undefined;
  let scope: 'user' | 'project' = 'user';
  let dir: string | undefined;
  let force = false;
  for (let i = 0; i < rest.length; i++) {
    const a = rest[i];
    const take = (name: string): string | undefined => {
      if (a === name) return rest[++i];
      if (a.startsWith(`${name}=`)) return a.slice(name.length + 1);
      return undefined;
    };
    if (a === '--force') force = true;
    else if (a === '--agent' || a.startsWith('--agent=')) agentsRaw = take('--agent');
    else if (a === '--scope' || a.startsWith('--scope=')) {
      const v = take('--scope');
      if (v !== 'user' && v !== 'project') return usage(out, 'skill install --scope must be user or project');
      scope = v;
    } else if (a === '--dir' || a.startsWith('--dir=')) dir = take('--dir');
    else return usage(out, `skill install: unknown argument "${a}"`);
  }
  if (agentsRaw === undefined && dir === undefined) {
    return usage(out, `skill install needs --agent <${Object.keys(SKILL_AGENTS).join('|')}|all> or --dir <skills folder>. \`${CLI_NAME} skill list\` shows the folders.`);
  }
  if (agentsRaw === '' || dir === '') return usage(out, 'skill install: --agent and --dir need a value');
  const results: Array<Installed | { error: string; remedy: string; agent: string }> = [];
  const targets: Array<[string, string]> = [];
  if (agentsRaw !== undefined) {
    const names = agentsRaw === 'all' ? skillTargets(Object.keys(SKILL_AGENTS), [], scope === 'user' ? process.env : {}) : agentsRaw.split(',').map((s) => s.trim());
    for (const name of names) {
      if (!(name in SKILL_AGENTS)) return usage(out, `skill install: unknown agent "${name}". The agents are: ${Object.keys(SKILL_AGENTS).join(', ')}, all`);
      targets.push([name, skillRoot(name, scope)]);
    }
  }
  if (dir !== undefined) targets.push(['dir', path.resolve(dir)]);
  for (const [agent, root] of targets) {
    try {
      const r = installInto(agent, root, force);
      results.push('error' in r ? { ...r, agent } : r);
    } catch (err: unknown) {
      results.push({ agent, error: err instanceof Error ? err.message : String(err), remedy: 'check that the folder is writable' });
    }
  }
  for (const r of results) {
    if ('error' in r) print(out, `${r.agent}: ${r.error}. Remedy: ${r.remedy}`);
    else print(out, `${r.agent}: ${r.action} ${r.dir}${r.from !== undefined && r.action === 'updated' ? ` (was ${r.from}, now ${CLI_VERSION})` : ` (${CLI_VERSION})`}`);
  }
  const failed = results.filter((r) => 'error' in r);
  if (failed.length > 0) {
    return failWithCode(out, `the skill was not installed for ${failed.map((r) => r.agent).join(', ')}`, 'E_IO', undefined, (failed[0] as { remedy: string }).remedy);
  }
  printJson(out, { ok: true, command: 'skill', version: CLI_VERSION, results });
  return EXIT_OK;
}
