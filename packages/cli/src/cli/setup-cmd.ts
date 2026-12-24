/**
 * `astra setup`: connects ASTra to the AI assistants on this computer, with the skill and the MCP server. The install scripts run it, so that the
 * questions are written once and work the same on every system. `--remove` takes out what it put in.
 */
import * as fs from 'fs';
import * as path from 'path';
import * as readline from 'node:readline/promises';
import { CLI_NAME, CLI_VERSION, EXIT_OK, type GlobalOpts, print, printJson } from './output';
import { failWithCode } from './errors';
import { hasHelpFlag, printCommandHelp, usage } from './usage';
import { selfCommand } from './self-command';
import { copyKey, copyLine, entryKey, findCopies, removeCopy, updatable } from './copies';
import { readState, scriptOf, stateFile, writeState } from '@attentionform/astra-mcp-server/update-check';
import { looksLikeAstra, missingProgram, registrationCommand, startsThisProgram } from './entries';
import { allowedDirError } from './named-files';
import { doctorChecks, printChecks } from './doctor-cmd';
import { ASSISTANTS, currentCommand, currentEnv, isDetected, register, unregister, type Env, documentsFolder } from './mcp-register';
import { allowedDirs, folderPath } from './entry-kept';
import { SKILL_AGENTS, hasSkill, installInto, removeSecondCopies, removeSkill, skillRoot, skillTargets } from './skill-cmd';

/** Asks one question and gives the answer. */
export type Ask = (question: string) => Promise<string>;

const IDS = () => Object.keys(ASSISTANTS);

const expandHome = (text: string, env: Env) => (text === '~' || text.startsWith('~/') || text.startsWith('~\\') ? path.join(env.home, text.slice(1)) : text);

const isFolder = (dir: string) => fs.existsSync(dir) && fs.statSync(dir).isDirectory();

/** The assistants named by a text such as `all`, `none`, `claude,cursor` or `1 3`; a string is what is wrong with it. */
function choose(text: string, found: string[]): string[] | string {
  const words = text.toLowerCase().split(/[\s,]+/).filter(Boolean);
  if (words.length === 1 && words[0] === 'none') return [];
  const ids: string[] = [];
  for (const word of words) {
    if (word === 'all') ids.push(...found);
    else if (/^\d+$/.test(word) && found[Number(word) - 1]) ids.push(found[Number(word) - 1]);
    else if (word in ASSISTANTS) ids.push(word);
    else return `"${word}" is not one of them`;
  }
  return [...new Set(ids)];
}

async function askAssistants(out: GlobalOpts, ask: Ask, found: string[]): Promise<string[]> {
  print(out, 'AI assistants found on this computer:');
  found.forEach((id, i) => print(out, `  ${i + 1}. ${ASSISTANTS[id].label} (${id})`));
  for (let tries = 0; tries < 3; tries++) {
    const chosen = choose((await ask('Set up which? Numbers or names, or none [all]: ')).trim() || 'all', found);
    if (typeof chosen !== 'string') return chosen;
    print(out, chosen);
  }
  return [];
}

/**
 * A folder as a person gives it at a question: typed, pasted with the quotes a file manager adds, or dragged into a terminal that puts a
 * backslash before each space.
 */
function folderTyped(answer: string, env: Env): string {
  const bare = answer.replace(/^(["'])(.*)\1$/, '$2');
  // Empty quotes name no folder; resolved as a path they would name the working folder.
  if (bare.trim() === '') return '';
  const dir = path.resolve(expandHome(bare, env));
  if (isFolder(dir) || env.platform === 'win32' || bare !== answer) return dir;
  const unescaped = path.resolve(expandHome(bare.replace(/\\(.)/g, '$1'), env));
  return isFolder(unescaped) ? unescaped : dir;
}

/** Asks for one folder after another until an empty answer. Null when no folder was named. */
async function askFolders(out: GlobalOpts, ask: Ask, env: Env): Promise<string[] | null> {
  const documents = documentsFolder(env);
  const suggestion = isFolder(documents) ? documents : null;
  const folders: string[] = [];
  print(out, 'Which folders may the assistants read and write through ASTra? Give one at a time.');
  // With no folder yet, three mistakes end the questions; after that only an empty answer does, so that no folder is left out unsaid.
  for (let misses = 0; folders.length > 0 || misses < 3; ) {
    const hint = folders.length > 0 ? ' (Enter to finish)' : suggestion ? ` [${suggestion}]` : '';
    const answer = (await ask(`Folder ${folders.length + 1}${hint}: `)).trim();
    if (answer === '' && folders.length > 0) return folders;
    const dir = answer === '' ? suggestion : folderTyped(answer, env);
    if (dir !== null && isFolder(dir)) {
      if (folders.includes(dir)) print(out, `"${dir}" is in the list already.`);
      else folders.push(dir);
      misses = 0;
    } else {
      print(out, dir === null || dir === '' ? 'Name a folder.' : `"${dir}" is not a folder.`);
      misses++;
    }
  }
  return null;
}

function remove(out: GlobalOpts, env: Env): number {
  const removed: string[] = [];
  const failed: string[] = [];
  const left: string[] = [];
  for (const id of IDS()) {
    try {
      const command = currentCommand(id, env);
      // An entry that starts another copy of ASTra (an npm install, say) belongs to that copy, and so does the skill there. One whose
      // program is gone belongs to nobody any more, such as this install under an earlier Node.js.
      if (command !== null && !startsThisProgram(command, env) && !(looksLikeAstra(command) && missingProgram(command) !== null)) {
        left.push(`the astra server in ${ASSISTANTS[id].label}: it starts ${command.join(' ')}`);
        continue;
      }
      if (command !== null && unregister(id, env).action === 'removed') removed.push(`the astra server in ${ASSISTANTS[id].label}`);
    } catch (err: unknown) {
      failed.push(`${ASSISTANTS[id].label}: ${err instanceof Error ? err.message : String(err)}`);
    }
    try {
      const dir = removeSkill(id, env.home, env.vars);
      if (dir) removed.push(dir);
    } catch (err: unknown) {
      failed.push(`${ASSISTANTS[id].label} skill: ${err instanceof Error ? err.message : String(err)}`);
    }
  }
  for (const line of removed) print(out, `removed ${line}`);
  for (const line of left) print(out, `left ${line}`);
  if (left.length > 0) print(out, `What was left belongs to another ASTra. Delete the \`astra\` entry in the assistant's settings, or run \`setup --remove\` with that copy if it has the command.`);
  if (removed.length === 0 && left.length === 0 && failed.length === 0) print(out, 'Nothing to remove.');
  if (failed.length > 0) return failWithCode(out, `not everything was removed. ${failed.join('; ')}`, 'E_IO', { removed, left }, 'remove the rest by hand');
  printJson(out, { ok: true, command: 'setup', version: CLI_VERSION, removed, left });
  return EXIT_OK;
}

/** With more than one install: says which is which, and offers to leave only this one. Nothing is removed without a yes. */
async function offerOneCopy(out: GlobalOpts, env: Env, ask: Ask | null, self: string[]): Promise<void> {
  const copies = findCopies(env, self).filter(updatable);
  const others = copies.filter((copy) => !copy.self);
  const file = stateFile(env.vars, env.home, env.platform);
  if (others.length === 0 || others.length === copies.length || readState(file).keepCopies) return;
  print(out, 'There is more than one copy of ASTra on this computer:');
  for (const copy of copies) print(out, `  ${copyLine(copy)}`);
  const answer = ask ? (await ask('Remove the others, so that only this one is left? [y/N] ')).trim().toLowerCase() : null;
  if (answer === null || !answer.startsWith('y')) {
    if (answer !== null) writeState({ keepCopies: true }, file);
    print(out, `Keeping more than one is fine: \`${CLI_NAME} update\` updates them all.`);
    return;
  }
  for (const copy of others) {
    try {
      // The entries move first, so that no assistant is left with a program that is gone.
      for (const id of IDS()) {
        const command = currentCommand(id, env);
        if (command === null || entryKey(command, env) !== copyKey(copy, env)) continue;
        // Everything the entry asked of the server stays: folders and flags.
        const asked = command.slice(scriptOf(command) === undefined ? 1 : 2);
        register(id, [...registrationCommand(env), 'mcp', ...(asked[0] === 'mcp' ? asked.slice(1) : asked)], env);
        print(out, `${ASSISTANTS[id].label}: server now starts this copy`);
      }
      removeCopy(copy, env);
      print(out, `removed ${copy.file}`);
    } catch (err: unknown) {
      print(out, `${copy.file} was not removed: ${err instanceof Error ? err.message : String(err)}`);
    }
  }
}

export async function cmdSetup(out: GlobalOpts, args: string[], env: Env = currentEnv(), ask?: Ask | null, self: string[] = selfCommand()): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'setup');
  let chosenText: string | undefined;
  const given: string[] = [];
  let skill = true;
  let mcp = true;
  let yes = false;
  let removing = false;
  for (let i = 0; i < args.length; i++) {
    const [flag, inline] = args[i].split(/=(.*)/s, 2);
    const value = () => inline ?? args[++i];
    if (flag === '--assistants') {
      chosenText = value();
      if (!chosenText) return usage(out, 'setup: --assistants needs names, all or none');
    } else if (flag === '--allowed-dir') {
      const dir = value();
      if (!dir) return usage(out, 'setup: --allowed-dir needs a folder');
      given.push(path.resolve(expandHome(dir, env)));
    } else if (args[i] === '--no-skill') skill = false;
    else if (args[i] === '--no-mcp') mcp = false;
    else if (args[i] === '--yes') yes = true;
    else if (args[i] === '--remove') removing = true;
    else return usage(out, `setup: unknown argument "${args[i]}"`);
  }
  if (removing) return remove(out, env);
  // Before anything is put in: the server would point into a folder that npm clears.
  if (mcp && self.some((part) => part.split(path.sep).includes('_npx'))) {
    return failWithCode(out, 'this program runs from a temporary npx folder', 'E_DEPENDENCY', {}, `install it first (npm install -g @attentionform/astra), or add --no-mcp to install only the skill`);
  }
  const badFolder = allowedDirError('setup', given);
  if (badFolder !== undefined) return usage(out, badFolder);

  let reader: readline.Interface | undefined;
  if (ask === undefined) {
    ask = null;
    if (!yes && !out.json && process.stdin.isTTY && process.stdout.isTTY) {
      reader = readline.createInterface({ input: process.stdin, output: process.stdout });
      const open = reader;
      ask = (question) => open.question(question);
    }
  }
  try {
    const found = IDS().filter((id) => isDetected(id, env));
    let ids: string[];
    if (chosenText !== undefined) {
      const chosen = choose(chosenText, found);
      if (typeof chosen === 'string') return usage(out, `setup: --assistants: ${chosen}. The assistants are: ${IDS().join(', ')}, all, none`);
      ids = chosen;
    } else if (found.length === 0) ids = [];
    else if (ask) ids = await askAssistants(out, ask, found);
    else if (yes) ids = found;
    else {
      return usage(out, `setup asks questions, so run it in a terminal, or say what to do: ${CLI_NAME} setup --yes, or ${CLI_NAME} setup --assistants <names> --allowed-dir <dir>`);
    }
    if (ids.length === 0) {
      print(out, found.length === 0 ? `No AI assistant was found on this computer. When you install one, run: ${CLI_NAME} setup` : `Nothing was set up. Run \`${CLI_NAME} setup\` to do it later.`);
      printJson(out, { ok: true, command: 'setup', version: CLI_VERSION, assistants: [], results: [] });
      return EXIT_OK;
    }

    // The folders of each assistant. Without --allowed-dir an assistant that is set up keeps the folders it has: a second run (an upgrade) never
    // widens or narrows what it may read and write. Only an assistant with no entry gets a folder now.
    const foldersOf = new Map<string, string[]>();
    if (mcp) {
      const needsFolder: string[] = [];
      for (const id of ids) {
        let entry: string[] | null = null;
        try {
          entry = given.length > 0 ? null : currentCommand(id, env);
        } catch {
          // What it has cannot be read, so it is given no folder here: registering says what is wrong with it.
          foldersOf.set(id, []);
          continue;
        }
        // An entry with no folder is left with none: the person who wrote it chose that.
        if (given.length > 0) foldersOf.set(id, given);
        else if (entry !== null) foldersOf.set(id, allowedDirs(entry));
        else needsFolder.push(id);
      }
      if (needsFolder.length > 0) {
        const documents = documentsFolder(env);
        const dirs = ask ? await askFolders(out, ask, env) : isFolder(documents) ? [documents] : null;
        if (dirs === null) return usage(out, 'setup: say which folder the assistants may read and write with --allowed-dir <dir>');
        for (const id of needsFolder) foldersOf.set(id, dirs);
      }
    }

    const results: Array<Record<string, unknown>> = [];
    const registered: string[] = [];
    const problems: string[] = [];
    const problem = (what: string, err: unknown) => {
      const why = err instanceof Error ? err.message : String(err);
      const remedy = (err as { remedy?: string } | null)?.remedy;
      const said = remedy ? `${why} (${remedy})` : why;
      problems.push(`${what}: ${said}`);
      // What state it was left in is in the remedy: a failed add can follow a removal.
      print(out, `${what}: failed. ${said}`);
    };
    const present = Object.keys(SKILL_AGENTS).filter((id) => hasSkill(id, env.home, env.vars));
    for (const id of skill ? skillTargets(ids, present, env.vars, env.home) : []) {
      try {
        const r = installInto(id, skillRoot(id, 'user', process.cwd(), env.home, env.vars), false);
        if ('error' in r) throw new Error(`${r.error}. ${r.remedy}`);
        results.push({ assistant: id, what: 'skill', action: r.action, path: r.dir });
        print(out, `${ASSISTANTS[id].label}: skill ${r.action} in ${r.dir}`);
      } catch (err: unknown) {
        problem(`${ASSISTANTS[id].label} skill`, err);
      }
    }
    if (skill) for (const dir of removeSecondCopies(env.home, env.vars)) print(out, `removed the second copy of the skill in ${dir}`);
    if (mcp) {
      for (const id of ids) {
        const command = [...registrationCommand(env), 'mcp', ...foldersOf.get(id)!.flatMap((dir) => ['--allowed-dir', dir])];
        try {
          const change = register(id, command, env);
          results.push({ assistant: id, what: 'mcp', ...change });
          // Kept as it is, for a drive that is not mounted comes back; but the person is told.
          for (const dir of allowedDirs(command).filter((folder) => !isFolder(folderPath(folder)))) {
            print(out, `${ASSISTANTS[id].label}: the folder ${dir} is not there. The server opens nothing in it until it is; to change the folders, run \`${CLI_NAME} setup --allowed-dir <dir>\`.`);
          }
          registered.push(id);
          print(out, `${ASSISTANTS[id].label}: server ${change.action} in ${change.file}${change.backup ? ` (before: ${change.backup})` : ''}`);
        } catch (err: unknown) {
          problem(`${ASSISTANTS[id].label} server`, err);
        }
      }
      for (const id of registered) {
        const dirs = foldersOf.get(id)!;
        print(out, `${ASSISTANTS[id].label} may read and write: ${dirs.length > 0 ? dirs.join(', ') : 'as its entry says (no folder named)'}`);
      }
    }
    await offerOneCopy(out, env, ask, self);
    // ASTra that cannot check a document cannot save one, so that is a setup that failed, whatever was written into the assistants.
    const checks = await doctorChecks(env);
    const broken = checks.filter((check) => check.state === 'broken');
    printChecks(out, checks);
    const wrong = [...problems, ...broken.map((check) => `${check.name}: ${check.detail}`)];
    if (wrong.length > 0) {
      return failWithCode(out, `setup was not complete. ${wrong.join('; ')}`, problems.length > 0 ? 'E_IO' : 'E_DEPENDENCY', { results, checks }, broken.find((check) => check.remedy)?.remedy ?? 'fix what is named and run setup again');
    }
    print(out, 'Restart the assistants to load ASTra.');
    printJson(out, { ok: true, command: 'setup', version: CLI_VERSION, assistants: ids, results, checks });
    return EXIT_OK;
  } finally {
    reader?.close();
  }
}
