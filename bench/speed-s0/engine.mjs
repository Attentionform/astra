// S0: the engine API and the SDK, one document per process.
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { cases, docPath, engine, meta, ref, require_, row, sample } from './lib.mjs';
import { read, reset } from './calls.mjs';

process.env.S0_REF = ref;
process.env.S0_LOG ??= path.join(process.cwd(), 's0-calls.log');
require_(path.join(import.meta.dirname, 'hook.cjs'));

const { Document, DocxParser, OperationEngine } = engine;
const bytes = readFileSync(docPath);
const runs = Number(process.env.RUNS ?? 7);
const open = () => Document.open(bytes);

async function measure(way, name, prepare, work, count = runs) {
  // Only the calls of the timed work count: the file is emptied after each preparation.
  let calls = '';
  const samples = await sample(count, async () => { const state = await prepare(); reset(process.env.S0_LOG); return state; }, async (state) => {
    await work(state);
    calls = read(process.env.S0_LOG);
  });
  row(way, name, samples, calls);
}

await measure('sdk', 'open', async () => null, () => open());

for (const [name, operations] of Object.entries(cases)) {
  const count = name.startsWith('500') ? Math.min(runs, 5) : runs;
  const failing = name.startsWith('failing');
  await measure('engine', name, async () => {
    const parser = new DocxParser(bytes);
    return new OperationEngine(await parser.getAST(), parser);
  }, async (e) => {
    const result = await e.executeBatch({ operations: operations() }).catch((error) => ({ success: false, error }));
    if (result.success === failing) throw new Error(`${name}: unexpected ${failing ? 'success' : 'failure'} ${JSON.stringify(result.errors ?? String(result.error)).slice(0, 300)}`);
  }, count);
  await measure('sdk', name, open, async (doc) => {
    const result = await doc.batch(operations()).catch((error) => ({ success: false, error }));
    if (result.success === failing) throw new Error(`${name}: unexpected ${failing ? 'success' : 'failure'} ${JSON.stringify(result.errors ?? String(result.error)).slice(0, 300)}`);
  }, count);
}

const edit = async () => {
  const doc = await open();
  await doc.batch(cases['one replace']());
  return doc;
};
await measure('sdk', 'dry run of one replace', open, (doc) => doc.batch(cases['one replace'](), { dryRun: true }));
await measure('sdk', 'save after one replace', edit, (doc) => doc.toBuffer());
await measure('sdk', 'save unchanged', open, (doc) => doc.toBuffer());
// A session saves more than once: the second save after a second edit.
await measure('sdk', 'second save after an edit', async () => {
  const doc = await edit();
  await doc.toBuffer();
  await doc.batch(cases['one replace']());
  return doc;
}, (doc) => doc.toBuffer());
await measure('sdk', 'normalize', open, (doc) => doc.normalize());
await measure('sdk', 'transaction with one replace', open, (doc) => doc.transaction((tx) => tx.replace(meta.targets[Math.floor(meta.targets.length / 2)], 'changed words')));
