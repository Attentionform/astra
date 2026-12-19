// Time composing long Markdown into a blank document: node compose.mjs <built checkout>
import { createRequire } from 'node:module';
import path from 'node:path';

const root = path.resolve(process.argv[2]);
const require = createRequire(path.join(root, 'packages/engine/package.json'));
const engine = require(path.join(root, 'packages/engine/dist/index.js'));
const { composeDocument } = require(path.join(root, 'packages/engine/dist/compose/markdown.js'));

const prose = (n) => Array.from({ length: n }, (_, i) => `Paragraph ${i} has a handful of ordinary words in it.`).join('\n\n');
const mixed = (n) => Array.from({ length: n }, (_, i) =>
  `## Part ${i}\n\nSome words about part ${i}.\n\n- one\n- two\n\n| a | b |\n|---|---|\n| ${i} | x |\n\nWords after the table.`).join('\n\n');

for (const [label, markdown] of [['prose 2500', prose(2500)], ['prose 10000', prose(10000)], ['mixed 300', mixed(300)]]) {
  const times = [];
  for (let run = 0; run < 3; run++) {
    const parser = new engine.DocxParser(engine.createBlankDocxBuffer('blank'));
    await parser.getAST();
    const start = performance.now();
    const result = await composeDocument(parser, markdown);
    times.push(performance.now() - start);
    if (result?.success === false) throw new Error(`${label}: ${JSON.stringify(result.errors).slice(0, 300)}`);
  }
  times.sort((a, b) => a - b);
  console.log(`compose\t${label}\t${times[1].toFixed(0)} ms`);
}
