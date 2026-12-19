// M8.5: what each copy of a large document costs, to choose what is worth replacing.
import { pathToFileURL } from 'node:url';
import { performance } from 'node:perf_hooks';
import path from 'node:path';

const load = (file) => import(pathToFileURL(path.resolve(process.argv[2], 'packages/engine/dist', file)).href);
const { Document } = await load('index.js');
const { cloneAST } = await load('internal.js');
const markdown = Array.from({ length: 10000 }, (_, i) => `Paragraph ${i} holds a few ordinary words.`).join('\n\n');
const doc = await Document.open(await (await Document.create({ markdown })).toBuffer());
const parser = doc._parser;
const ast = doc._ast;

function time(name, work, runs = 9) {
  const samples = [];
  for (let run = 0; run < runs; run++) {
    const start = performance.now();
    work();
    samples.push(performance.now() - start);
  }
  samples.sort((a, b) => a - b);
  console.log(`${name}\t${samples[Math.floor(runs / 2)].toFixed(0)} ms (min ${samples[0].toFixed(0)})`);
}

time('serialize the body', () => parser.readDocumentXml());
time('tree copy of the body', () => parser.getDocumentDom().cloneNode(true));
time('cloneAST', () => cloneAST(ast));
time('package snapshot', () => parser.capturePackageSnapshot());
time('rezip', () => parser.rezip(), 5);
