/**
 * The `astra` entries that assistants hold: what program each one starts, whether it is still there, and which of them is this program. `setup`
 * writes and removes them by these rules, and `doctor` reports on them.
 */
import fs from 'node:fs';
import path from 'node:path';
import { allowedDirs, folderPath } from './entry-kept';
import { ASSISTANTS, currentCommand, findProgram, type Env } from './mcp-register';
import { SKILL_AGENTS, SKILL_NAME, skillRoot } from './skill-cmd';
import { selfCommand } from './self-command';
import { realPath, scriptOf } from '@attentionform/astra-mcp-server/update-check';
import { CLI_NAME, CLI_VERSION } from './output';
import type { DoctorCheck } from './doctor-cmd';

/** The path with links followed, for comparing: Windows does not tell capitals apart. */
function real(file: string, env: Env): string {
  const resolved = realPath(file);
  return env.platform === 'win32' ? resolved.toLowerCase() : resolved;
}

/** Whether an entry starts this install of ASTra: the same program, and under Node the same script. */
export function startsThisProgram(command: string[], env: Env): boolean {
  return selfCommand().every((part, i) => command[i] !== undefined && real(command[i], env) === real(part, env));
}

const nameOf = (file: string): string => path.basename(file).toLowerCase().replace(/\.(exe|cmd)$/, '');
const isAstraName = (name: string): boolean => name === 'astra' || name === 'astra-mcp-server';

/**
 * Whether an entry starts some ASTra, by the name of its program or of the script Node runs: the package's own file, or the link of the same
 * name that npm puts in `bin`.
 */
export function looksLikeAstra(command: string[]): boolean {
  if (isAstraName(nameOf(command[0] ?? ''))) return true;
  if (/^node(js)?$/i.test(nameOf(command[0] ?? '')) && isAstraName(nameOf(command[1] ?? ''))) return true;
  return command.some((part) => /@attentionform[\\/]astra(-mcp-server)?([\\/@]|$)/.test(part));
}

/** The program or script of an entry that is not on this computer any more; null when both are, or are looked up on PATH. */
export function missingProgram(command: string[]): string | null {
  const [program, script] = command;
  if (path.isAbsolute(program) && !fs.existsSync(program)) return program;
  if (/^node(js)?$/i.test(nameOf(program)) && script !== undefined && path.isAbsolute(script) && !fs.existsSync(script)) return script;
  return null;
}

/**
 * The command that an entry is given to start this program. Under Node, the `node` on PATH is written when it is the Node that runs now: a link
 * such as Homebrew's stays after an upgrade, the versioned path behind it does not.
 */
export function registrationCommand(env: Env): string[] {
  const [program, script, ...rest] = selfCommand();
  if (script === undefined) return [program];
  // The package's own file, not the link in `bin` that was typed.
  const own = [program, scriptOf([program, script]) ?? script, ...rest];
  const onPath = findProgram('node', env);
  return onPath !== null && real(onPath, env) === real(own[0], env) ? [onPath, ...own.slice(1)] : own;
}

const STAMP = /^ {2}astra-version: "([^"]*)"$/m;

/** The version stamped in the skill that ASTra installed for an assistant; null when there is none. */
function skillVersion(id: string, env: Env): string | null {
  if (!(id in SKILL_AGENTS)) return null;
  try {
    return STAMP.exec(fs.readFileSync(path.join(skillRoot(id, 'user', process.cwd(), env.home, env.vars), SKILL_NAME, 'SKILL.md'), 'utf8'))?.[1] ?? null;
  } catch {
    return null;
  }
}

/** The assistants that have the skill of ASTra. */
export const installedSkills = (env: Env): string[] => Object.keys(ASSISTANTS).filter((id) => skillVersion(id, env) !== null);

/** One check for each assistant that has an ASTra entry or skill: a missing program or a skill of another version is reported. */
export function assistantChecks(env: Env): DoctorCheck[] {
  const checks: DoctorCheck[] = [];
  for (const [id, assistant] of Object.entries(ASSISTANTS)) {
    const name = `${assistant.label} setup`;
    let command: string[] | null;
    try {
      command = currentCommand(id, env);
    } catch (err: unknown) {
      checks.push({ name, state: 'missing', detail: err instanceof Error ? err.message : String(err), remedy: (err as { remedy?: string }).remedy ?? `run \`${CLI_NAME} setup\`` });
      continue;
    }
    const skill = skillVersion(id, env);
    if (command === null && skill === null) continue;
    const wrong: string[] = [];
    const gone = command === null ? null : missingProgram(command);
    if (gone !== null) wrong.push(`the server entry starts ${gone}, which is not there`);
    for (const dir of allowedDirs(command)) {
      if (!fs.existsSync(folderPath(dir))) wrong.push(`the folder ${dir} of the server entry is not there`);
    }
    if (skill !== null && skill !== CLI_VERSION) wrong.push(`the skill is from version ${skill} (this is ${CLI_VERSION})`);
    checks.push(
      wrong.length > 0
        ? { name, state: 'missing', detail: wrong.join('; '), remedy: `run \`${CLI_NAME} setup\`` }
        : { name, state: 'ok', detail: command === null ? 'skill' : `server starts ${command.join(' ')}` },
    );
  }
  return checks;
}
