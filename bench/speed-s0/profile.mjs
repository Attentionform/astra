// S0: where the time of one kind of call goes, from the V8 profiler. Only the measured call is profiled.
// Usage: node profile.mjs <checkout> <fixtures> <doc> <case>
import { appendFileSync, readFileSync } from 'node:fs';
import { Session } from 'node:inspector/promises';
import { cases, docName, docPath, engine } from './lib.mjs';

const what = process.argv[5];
const { Document } = engine;
const bytes = readFileSync(docPath);
const open = () => Document.open(bytes);
const edited = async () => {
  const doc = await open();
  await doc.batch(cases['one replace']());
  return doc;
};
const calls = {
  'one replace': [open, (doc) => doc.batch(cases['one replace']())],
  '500 replaces': [open, (doc) => doc.batch(cases['500 replaces']())],
  '500 inserts': [open, (doc) => doc.batch(cases['500 inserts']())],
  'save after one replace': [edited, (doc) => doc.toBuffer()],
  'save unchanged': [open, (doc) => doc.toBuffer()],
  open: [async () => null, () => open()],
};
const [prepare, work] = calls[what];

const session = new Session();
session.connect();
await session.post('Profiler.enable');
await session.post('Profiler.setSamplingInterval', { interval: 200 });

const inclusive = new Map();
const own = new Map();
let total = 0;
const runs = 3;
await work(await prepare());
for (let run = 0; run < runs; run++) {
  const state = await prepare();
  globalThis.gc?.();
  await session.post('Profiler.start');
  await work(state);
  const { profile } = await session.post('Profiler.stop');
  const frames = new Map(profile.nodes.map((node) => [node.id, node.callFrame]));
  const parents = new Map();
  for (const node of profile.nodes) for (const child of node.children ?? []) parents.set(child, node.id);
  const key = (frame) => `${frame.functionName || '(anonymous)'}  ${frame.url.split('/packages/').pop().split('node_modules/').pop()}:${frame.lineNumber + 1}`;
  profile.samples.forEach((id, i) => {
    const delta = Math.max(0, profile.timeDeltas[i] ?? 0) / 1000;
    const leaf = frames.get(id);
    if (leaf.functionName === '(idle)') return;
    total += delta;
    own.set(key(leaf), (own.get(key(leaf)) ?? 0) + delta);
    const seen = new Set();
    for (let at = id; at !== undefined; at = parents.get(at)) {
      const frame = frames.get(at);
      if (frame.url && !frame.url.startsWith('node:inspector') && !frame.url.endsWith('.mjs')) seen.add(key(frame));
    }
    for (const name of seen) inclusive.set(name, (inclusive.get(name) ?? 0) + delta);
  });
}

const lines = [`## ${docName}, ${what}: ${(total / runs).toFixed(0)} ms per call while profiled`, '', 'Time inside a function and all it calls:'];
const top = (map, count) => [...map].sort((a, b) => b[1] - a[1]).slice(0, count);
for (const [name, ms] of top(inclusive, 60)) lines.push(`${(ms / runs).toFixed(0).padStart(6)} ms ${((100 * ms) / total).toFixed(0).padStart(3)}%  ${name}`);
lines.push('', 'Own time:');
for (const [name, ms] of top(own, 25)) lines.push(`${(ms / runs).toFixed(0).padStart(6)} ms ${((100 * ms) / total).toFixed(0).padStart(3)}%  ${name}`);
const text = `${lines.join('\n')}\n\n`;
console.log(text);
if (process.env.S0_PROFILE_OUT) appendFileSync(process.env.S0_PROFILE_OUT, text);
