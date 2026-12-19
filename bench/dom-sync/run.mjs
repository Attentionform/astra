// Times edits on a large document with the built engine of the checkout named by the first argument.
import { pathToFileURL } from 'node:url';
import { performance } from 'node:perf_hooks';
import path from 'node:path';

const { Document } = await import(pathToFileURL(path.resolve(process.argv[2], 'packages/engine/dist/index.js')).href);
const markdown = Array.from({ length: 10000 }, (_, i) => `Paragraph ${i} holds a few ordinary words.`).join('\n\n');
const seedDoc = await Document.create({ markdown });
const first = seedDoc.ast.sections[0].nodes[0].id;
await seedDoc.batch([
  { action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Header' },
  { action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'Footer' },
  { action: 'footnote', anchor: first, text: 'A note' },
]);
const seed = await seedDoc.toBuffer();

async function time(name, operations, runs = 5) {
  if (process.env.ONLY && name !== process.env.ONLY) return;
  const samples = [];
  for (let run = 0; run < runs; run++) {
    const doc = await Document.open(seed);
    const ids = doc.ast.sections.flatMap((s) => s.nodes.map((n) => n.id));
    const ops = operations(ids);
    const start = performance.now();
    await doc.batch(ops);
    samples.push(performance.now() - start);
  }
  samples.sort((a, b) => a - b);
  console.log(`${name}\t${samples[Math.floor(samples.length / 2)].toFixed(0)} ms (min ${samples[0].toFixed(0)})`);
}

await time('one replace', (ids) => [{ action: 'replace', target: ids[5000], text: 'changed words' }], 9);
await time('10 replaces', (ids) => Array.from({ length: 10 }, (_, i) => ({ action: 'replace', target: ids[i * 900], text: 'changed words' })));
await time('100 replaces', (ids) => Array.from({ length: 100 }, (_, i) => ({ action: 'replace', target: ids[i * 90], text: 'changed words' })));
await time('500 replaces', (ids) => Array.from({ length: 500 }, (_, i) => ({ action: 'replace', target: ids[i * 19], text: 'changed words' })), 3);
await time('500 inserts', () => Array.from({ length: 500 }, (_, i) => ({ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: `new ${i}` })), 3);
