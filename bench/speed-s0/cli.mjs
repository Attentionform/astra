// S0: the same edits through the command line, one process for each call.
import { spawnSync } from 'node:child_process';
import { mkdtempSync, writeFileSync } from 'node:fs';
import { copyFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { cases, docPath, ref, row, sample } from './lib.mjs';
import { read, reset } from './calls.mjs';

const cli = path.join(ref, 'packages/cli/dist/cli.js');
const work = mkdtempSync(path.join(os.tmpdir(), 's0-cli-'));
const log = path.join(work, 'calls.log');
const env = { ...process.env, S0_REF: ref, S0_LOG: log, NODE_OPTIONS: `-r ${path.join(import.meta.dirname, 'zip-hook.cjs')}` };
const run = (args, status = 0, environment = env) => {
  const result = spawnSync(process.execPath, [cli, ...args], { env: environment, cwd: work, encoding: 'utf8', maxBuffer: 1 << 28 });
  if (result.status !== status) throw new Error(`${args.join(' ')}: exit ${result.status}: ${(result.stderr || result.stdout).slice(0, 400)}`);
};

const runs = Number(process.env.RUNS ?? 7);
let n = 0;
// A new folder for each call: the history of an earlier call must not be there.
const fresh = async () => {
  const file = path.join(mkdtempSync(path.join(work, 'd')), 'doc.docx');
  await copyFile(docPath, file);
  return file;
};

async function measure(name, prepare, work_, count = runs) {
  let calls = '';
  const samples = await sample(count, async () => { const state = await prepare(); reset(log); return state; }, async (state) => {
    await work_(state);
    calls = read(log);
  });
  row('cli', name, samples, calls);
}

// Process start alone, without the hook.
const bare = { ...process.env };
await measure('process start (--version)', async () => n++, () => run(['--version'], 0, bare));
await measure('inspect (open and read)', fresh, (file) => run(['inspect', file, '--limit', '20']));
for (const [name, operations] of Object.entries(cases)) {
  const count = name.startsWith('500') ? Math.min(runs, 5) : runs;
  const ops = path.join(work, `${n++}.json`);
  writeFileSync(ops, JSON.stringify(operations()));
  const status = name.startsWith('failing') ? 1 : 0;
  await measure(name, fresh, (file) => run(['batch', file, ops], status), count);
  if (name === 'one replace') await measure('one replace, --no-validate', fresh, (file) => run(['batch', file, ops, '--no-validate']), count);
  if (name === 'one replace') await measure('one replace, --no-history', fresh, (file) => run(['batch', file, ops, '--no-history']), count);
  if (name === 'one replace') await measure('one replace, --dry-run', fresh, (file) => run(['batch', file, ops, '--dry-run']), count);
}
