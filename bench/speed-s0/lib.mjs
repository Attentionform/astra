// S0: shared helpers. Every measurement runs the built packages of the checkout named by the first argument.
import { appendFileSync, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { performance } from 'node:perf_hooks';
import path from 'node:path';

export const ref = path.resolve(process.argv[2]);
export const fixtures = path.resolve(process.argv[3]);
export const docName = process.argv[4];
export const require_ = createRequire(path.join(ref, 'package.json'));
export const engine = require_(path.join(ref, 'packages/engine/dist/index.js'));
export const docPath = path.join(fixtures, `${docName}.docx`);
export const meta = JSON.parse(readFileSync(path.join(fixtures, `${docName}.json`), 'utf8'));

export function summary(samples) {
  const sorted = [...samples].sort((a, b) => a - b);
  const median = sorted[Math.floor(sorted.length / 2)];
  return { median, min: sorted[0], max: sorted[sorted.length - 1], n: sorted.length };
}

export function row(way, name, samples, extra = '') {
  const s = summary(samples);
  const line = [way, docName, name, s.median.toFixed(0), s.min.toFixed(0), s.max.toFixed(0), s.n, extra].join('\t');
  console.log(line);
  if (process.env.S0_OUT) appendFileSync(process.env.S0_OUT, `${line}\n`);
}

export async function once(work) {
  const start = performance.now();
  await work();
  return performance.now() - start;
}

/** `runs` timed calls after one that only warms the code up. `prepare` is not timed. */
export async function sample(runs, prepare, work) {
  const samples = [];
  for (let run = 0; run <= runs; run++) {
    const state = await prepare();
    globalThis.gc?.();
    const ms = await once(() => work(state));
    if (run > 0) samples.push(ms);
  }
  return samples;
}

const spread = (ids, count) => Array.from({ length: count }, (_, i) => ids[Math.floor((i * ids.length) / count)]);
const replace = (target) => ({ action: 'replace', target, text: 'changed words' });

export const cases = {
  'one replace': () => [replace(meta.targets[Math.floor(meta.targets.length / 2)])],
  '100 replaces': () => spread(meta.targets, 100).map(replace),
  '500 replaces': () => spread(meta.targets, 500).map(replace),
  '500 inserts': () => Array.from({ length: 500 }, (_, i) => ({ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: `new ${i}` })),
  'failing batch of 100': () => [...spread(meta.targets, 99).map(replace), replace('00000000')],
};
