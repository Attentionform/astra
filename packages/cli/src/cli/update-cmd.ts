/**
 * `astra update`: brings every ASTra program in use to the newest version, each the way it was installed, then refreshes the skill. It lists
 * the copies first and changes nothing without a yes. Packages of a project and Docker images belong to their owners and are not touched.
 */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import * as readline from 'node:readline/promises';
import { spawn as spawnNode } from 'node:child_process';
import spawn from 'cross-spawn';
import {
  channelOf,
  compareVersions,
  DAY,
  installOf,
  latestVersion,
  newerVersion,
  noticesAllowed,
  npmCommand,
  readState,
  refreshState,
  releaseBase,
  refusedAddress,
  releaseFile,
  RELEASES,
  stateFile,
  writeState,
} from '@attentionform/astra-mcp-server/update-check';
import { CLI_NAME, CLI_VERSION, EXIT_OK, type GlobalOpts, print, printJson } from './output';
import { failWithCode } from './errors';
import { hasHelpFlag, printCommandHelp, usage } from './usage';
import { copyLine, findCopies, updatable, versionOf, type Copy } from './copies';
import { currentEnv, findProgram, type Env } from './mcp-register';
import { installedSkills } from './entries';
import { selfCommand } from './self-command';
import type { Ask } from './setup-cmd';

/** How a person updates a copy that `astra update` leaves alone. */
function howTo(copy: Copy, target: string): string {
  switch (copy.kind) {
    case 'homebrew':
      return 'run `brew upgrade astra`';
    case 'winget':
      return 'run `winget upgrade Attentionform.Astra`';
    case 'docker':
      return `pull the image of version ${target} and start the container again`;
    case 'npx':
      if (!copy.command.some((part) => part.startsWith('@attentionform/') && !part.endsWith('@latest'))) return 'it takes the newest version when the assistant starts again';
      return `in the settings entry, change ${copy.command.find((part) => part.startsWith('@attentionform/'))} to ${copy.pkg}@${target}`;
    case 'npm-project':
      return `run \`npm install ${copy.pkg}@${target}\` in that project`;
    case 'pnpm':
      return `run \`pnpm add -g ${copy.pkg}@${target}\``;
    case 'yarn':
      return `run \`yarn global add ${copy.pkg}@${target}\``;
    case 'standalone':
    case 'npm-global':
      return 'its version cannot be read: install it again';
    default:
      return 'update the source checkout';
  }
}

async function runInstaller(copy: Copy, target: string, env: Env, quiet: boolean): Promise<void> {
  const windows = env.platform === 'win32';
  const name = windows ? 'install.ps1' : 'install.sh';
  const base = releaseBase(env.vars);
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-update-'));
  try {
    // The installer of the release that is installed: it knows the files of that release, and checks the archive against SHA256SUMS.
    const script = path.join(tmp, name);
    fs.writeFileSync(script, await releaseFile(`${base}/download/v${target}/${name}`, 60_000));
    const dir = path.dirname(copy.file);
    const args = windows
      ? ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', script, '-Version', target, '-Dir', dir, '-NoSetup', '-NoPath']
      : [script, '--version', target, '--dir', dir, '--no-setup'];
    // Windows PowerShell by its own folder: the PATH of a program that an assistant starts may not have it.
    const powershell = path.join(env.vars.SystemRoot ?? 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
    const result = spawn.sync(windows ? (fs.existsSync(powershell) ? powershell : 'powershell.exe') : 'sh', args, { encoding: 'utf8', stdio: quiet ? 'pipe' : 'inherit', env: { ...env.vars, ASTRA_DOWNLOAD_BASE: base }, timeout: 600_000 });
    if (result.status !== 0) throw new Error(`the installer ended with ${result.status ?? result.error?.message}${quiet ? `: ${String(result.stderr).trim().slice(-300)}` : ''}`);
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
  }
}

function runNpm(copy: Copy, target: string, env: Env, quiet: boolean): void {
  const [program, ...first] = npmCommand(copy.command[0]);
  const result = spawn.sync(program, [...first, 'install', '-g', '--prefix', copy.prefix!, `${copy.pkg}@${target}`], {
    encoding: 'utf8',
    stdio: quiet ? 'pipe' : 'inherit',
    env: env.vars,
    timeout: 600_000,
  });
  if (result.status !== 0) throw new Error(`npm install ended with ${result.status ?? result.error?.message}${quiet ? `: ${String(result.stderr).trim().slice(-300)}` : ''}`);
}

/** Writes the skill of the new version where one is installed, with a program that has it. */
function refreshSkills(updated: Copy[], env: Env, quiet: boolean): string | null {
  const agents = installedSkills(env);
  const program = updated.filter((c) => c.pkg !== '@attentionform/astra-mcp-server').sort((a, b) => Number(b.self) - Number(a.self))[0];
  if (agents.length === 0 || program === undefined) return null;
  const [command, ...first] = program.command;
  const result = spawn.sync(command, [...first, 'skill', 'install', '--agent', agents.join(',')], { encoding: 'utf8', stdio: quiet ? 'pipe' : 'inherit', env: env.vars, timeout: 60_000 });
  return result.status === 0 ? null : `the skill was not refreshed: run \`${CLI_NAME} skill install --agent ${agents.join(',')}\``;
}

export async function cmdUpdate(out: GlobalOpts, args: string[], env: Env = currentEnv(), ask?: Ask | null, self: string[] = selfCommand()): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'update');
  let check = false;
  let yes = false;
  let thisOnly = false;
  let wanted: string | undefined;
  for (let i = 0; i < args.length; i++) {
    const [flag, inline] = args[i].split(/=(.*)/s, 2);
    const value = () => inline ?? args[++i];
    if (args[i] === '--check') check = true;
    else if (args[i] === '--yes') yes = true;
    else if (args[i] === '--this-only') thisOnly = true;
    else if (flag === '--version') {
      wanted = value()?.replace(/^v/, '');
      if (!wanted || !/^\d+\.\d+\.\d+$/.test(wanted)) return usage(out, 'update: --version needs a version such as 0.6.0');
    } else if (flag === '--notice') {
      const to = value();
      if (to !== 'on' && to !== 'off') return usage(out, 'update: --notice is on or off');
      writeState({ notices: to === 'on' }, stateFile(env.vars, env.home, env.platform));
      print(out, `The notice about new versions is ${to}.`);
      printJson(out, { ok: true, command: 'update', version: CLI_VERSION, notice: to });
      return EXIT_OK;
    } else if (args[i] === '--refresh-check') {
      // Started in the background by the terminal notice.
      await refreshState(installOf(self, env.platform), env.vars, stateFile(env.vars, env.home, env.platform), self[0]);
      return EXIT_OK;
    } else return usage(out, `update: unknown argument "${args[i]}"`);
  }

  const found = findCopies(env, self);
  const copies = thisOnly ? found.filter((c) => c.self) : found;
  const latest = new Map<string, Promise<string>>();
  const targetOf = (copy: Copy): Promise<string> => {
    if (wanted !== undefined) return Promise.resolve(wanted);
    const channel = copy.pkg ?? 'release';
    if (!latest.has(channel)) {
      const kind = copy.kind === 'docker' || copy.kind === 'source' ? 'standalone' : copy.kind;
      // Asked through the npm of the copy itself, so that its registry and proxy settings apply.
      const node = copy.pkg !== undefined && copy.kind !== 'npx' ? copy.command[0] : (findProgram('node', env) ?? process.execPath);
      latest.set(channel, latestVersion({ kind, pkg: copy.pkg, file: copy.file }, env.vars, node));
    }
    return latest.get(channel)!;
  };
  const rows: { copy: Copy; target: string | null; problem?: string }[] = [];
  for (const copy of copies) {
    try {
      rows.push({ copy, target: await targetOf(copy) });
    } catch (err: unknown) {
      rows.push({ copy, target: null, problem: err instanceof Error ? err.message.split('\n')[0] : String(err) });
    }
  }
  const stale = rows.filter((r) => r.target !== null && r.copy.version !== null && (wanted !== undefined ? r.copy.version !== r.target : compareVersions(r.copy.version, r.target) < 0));
  const todo = stale.filter((r) => updatable(r.copy));
  for (const { copy, target, problem } of rows) {
    const note = problem !== undefined ? `the newest version could not be read: ${problem}` : stale.some((r) => r.copy === copy) ? (updatable(copy) ? `will change to ${target}` : `to get ${target}: ${howTo(copy, target!)}`) : copy.version === null ? howTo(copy, target!) : copy.version === target ? `up to date (the newest version is ${target})` : `newer than the newest published version, ${target}`;
    print(out, `${copyLine(copy)}\n      ${note}`);
  }
  // A release address of one's own is said before anything is fetched from it and run.
  const base = releaseBase(env.vars);
  if (base !== RELEASES && rows.some((r) => r.copy.kind === 'standalone')) print(out, `Releases are read from ${base} (ASTRA_DOWNLOAD_BASE).`);
  print(out, 'Packages that a project depends on (npm, pip) and Docker images are updated in their project; this command does not touch them.');
  const report = rows.map(({ copy, target, problem }) => ({ kind: copy.kind, path: copy.file, version: copy.version, target, usedBy: copy.usedBy, self: copy.self, ...(problem ? { problem } : {}) }));
  const done = (extra: Record<string, unknown>) => printJson(out, { ok: true, command: 'update', version: CLI_VERSION, copies: report, ...extra });

  const unread = rows.every((r) => r.target === null);
  const refused = refusedAddress(base);
  // Only the installed program is read from that address.
  if (refused !== null && rows.some((r) => r.copy.kind === 'standalone') && (unread || (!check && todo.some((r) => r.copy.kind === 'standalone')))) {
    return failWithCode(out, `nothing was changed: ${refused}`, 'E_SECURITY', { copies: report }, 'use an https address in ASTRA_DOWNLOAD_BASE, or unset it');
  }
  if (unread) return failWithCode(out, 'the newest version could not be read, so nothing was changed', 'E_IO', { copies: report }, 'check the network, or name a version with --version');
  if (check || todo.length === 0) {
    if (todo.length === 0) print(out, 'Nothing to update here.');
    done({ updated: [] });
    return EXIT_OK;
  }

  let reader: readline.Interface | undefined;
  if (ask === undefined) {
    ask = null;
    if (!yes && !out.json && process.stdin.isTTY && process.stdout.isTTY) {
      reader = readline.createInterface({ input: process.stdin, output: process.stdout });
      const open = reader;
      ask = (question) => open.question(question);
    }
  }
  let selected = todo;
  try {
    if (!yes) {
      if (!ask) return usage(out, `update: nothing was changed. Ask the person, then run \`${CLI_NAME} update --yes\``);
      if (todo.length > 1 && readState(stateFile(env.vars, env.home, env.platform)).keepCopies && todo.some((r) => r.copy.self)) {
        const which = (await ask('You keep more than one copy. Update all of them, or only this one? [all/this] ')).trim().toLowerCase();
        if (which.startsWith('t')) selected = todo.filter((r) => r.copy.self);
      }
      const answer = (await ask(`Update ${selected.length === 1 ? 'it' : `these ${selected.length}`}? [Y/n] `)).trim().toLowerCase();
      if (answer !== '' && !answer.startsWith('y')) {
        print(out, 'Nothing was changed.');
        done({ updated: [] });
        return EXIT_OK;
      }
    }
  } finally {
    reader?.close();
  }

  const updated: Copy[] = [];
  const problems: string[] = [];
  // The copy that runs now goes last: replacing its files is the step that can disturb this process.
  for (const { copy, target } of [...selected].sort((a, b) => Number(a.copy.self) - Number(b.copy.self))) {
    try {
      if (copy.kind === 'standalone') await runInstaller(copy, target!, env, out.json);
      else runNpm(copy, target!, env, out.json);
      const now = versionOf(copy.command);
      if (now !== target) throw new Error(`it still says ${now ?? 'no version'}`);
      updated.push({ ...copy, version: now });
      print(out, `updated ${copy.file} to ${target}`);
    } catch (err: unknown) {
      problems.push(`${copy.file}: ${err instanceof Error ? err.message : String(err)}`);
    }
  }
  const skill = updated.length > 0 ? refreshSkills(updated, env, out.json) : null;
  if (skill !== null) problems.push(skill);
  if (updated.length > 0) print(out, 'Restart your AI assistants to load the new version.');
  if (problems.length > 0) {
    return failWithCode(out, `not everything was updated. ${problems.join('; ')}`, 'E_IO', { copies: report, updated: updated.map((c) => c.file) }, 'close the assistants that use ASTra and run the update again');
  }
  done({ updated: updated.map((c) => c.file) });
  return EXIT_OK;
}

/** After a command in a terminal: one line a day when a newer version is known, and a check in the background for the next time. */
export function terminalNotice(out: GlobalOpts, command: string, env: Env = currentEnv(), self: string[] = selfCommand(), terminal = Boolean(process.stdout.isTTY && process.stderr.isTTY)): void {
  if (out.json || !terminal || ['update', 'mcp', 'setup', 'skill', 'session', 'help', '--help', '-h', 'version', '--version', '-v'].includes(command)) return;
  try {
    const install = installOf(self, env.platform);
    const file = stateFile(env.vars, env.home, env.platform);
    const state = readState(file);
    if (install.kind === 'npx' || !noticesAllowed(install, env.vars, state)) return;
    const now = Date.now();
    const latest = newerVersion(install, CLI_VERSION, state);
    const channel = channelOf(install);
    const seen = state.channels?.[channel];
    if (latest !== null && now - (seen?.shownAt ?? 0) >= DAY) {
      process.stderr.write(`${CLI_NAME}: version ${latest} is available (this is ${CLI_VERSION}). Run \`${CLI_NAME} update\`. To stop this notice: ${CLI_NAME} update --notice off\n`);
      writeState({ channels: { [channel]: { shownAt: now } } }, file);
    }
    if (now - (seen?.checkedAt ?? 0) >= DAY) {
      writeState({ channels: { [channel]: { checkedAt: now } } }, file);
      spawnNode(self[0], [...self.slice(1), 'update', '--refresh-check'], { detached: true, stdio: 'ignore', windowsHide: true, env: env.vars }).unref();
    }
  } catch {
    /* a notice never fails a command */
  }
}
