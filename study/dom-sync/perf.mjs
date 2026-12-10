// DOM-sync study, timing part. Runs on a GitHub runner only (study-dom-sync.yml).
//
// Measures what the DOM-first design (ASTRA_DOM_FIRST_INDEX_DESIGN.md, decision 3) says to measure before any rewrite:
// the cost of a small edit on a large document and on a document with large media, and how much of it is the copy the
// engine makes before every batch (cloneAST + capturePackageSnapshot) and the per-node checksums.
// Usage: node study/dom-sync/perf.mjs <out.json>
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { createRequire } from 'node:module';
const ENGINE = path.resolve('packages/engine/dist');
const require = createRequire(path.join(ENGINE, 'index.js'));
const engine = require(path.join(ENGINE, 'internal.js'));
const { DocxParser, OperationEngine, createBlankDocxBuffer, cloneAST, calculateNodeChecksumSync, searchDocument, AdmZip } = engine;
const { composeDocument } = require(path.join(ENGINE, 'compose/markdown.js'));
const out = process.argv[2] ?? 'perf.json';
const REPS = 7;

const median = (xs) => { const s = [...xs].sort((a, b) => a - b); return s[Math.floor(s.length / 2)]; };
const now = () => Number(process.hrtime.bigint()) / 1e6;
async function time(fn, reps = REPS) { const t = []; for (let i = 0; i < reps; i++) { const a = now(); await fn(i); t.push(now() - a); } return { median: +median(t).toFixed(2), min: +Math.min(...t).toFixed(2), max: +Math.max(...t).toFixed(2) }; }
const rssMb = () => +(process.memoryUsage().rss / 1048576).toFixed(1);

const words = 'alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi omicron pi rho sigma tau upsilon'.split(' ');
const sentence = (i, n) => Array.from({ length: n }, (_, k) => words[(i * 7 + k * 3) % words.length]).join(' ') + '.';

async function buildTextDoc(paragraphs) {
  const p = new DocxParser(createBlankDocxBuffer('blank')); await p.getAST();
  const parts = [];
  for (let i = 0; i < paragraphs; i++) {
    if (i % 50 === 0) parts.push(`## Section ${i / 50 + 1}`);
    parts.push(`Paragraph ${i} ${sentence(i, 40)}`);
    if (i % 400 === 0) parts.push('| A | B | C |\n|---|---|---|\n| 1 | 2 | 3 |\n| 4 | 5 | 6 |');
  }
  const r = await composeDocument(p, parts.join('\n\n') + '\n');
  if (r && r.success === false) throw new Error('compose failed: ' + JSON.stringify(r.errors).slice(0, 200));
  return p.rezip();
}
function withMedia(buf, megabytes) {
  const z = new AdmZip(buf);
  // Random bytes do not compress, so the package really carries the weight. The part is not referenced; the engine
  // still holds and copies every zip entry.
  for (let i = 0; i < megabytes / 5; i++) z.addFile(`word/media/big${i + 1}.bin`, crypto.randomBytes(5 * 1048576));
  return z.toBuffer();
}

async function measure(label, buf) {
  const r = { label, bytes: buf.length };
  const docXml = new AdmZip(buf).readAsText('word/document.xml');
  r.documentXmlBytes = Buffer.byteLength(docXml);
  let parser, ast;
  r.open = await time(async () => { parser = new DocxParser(buf); ast = await parser.getAST(); }, 3);
  r.rssAfterOpenMb = rssMb();
  const nodes = ast.sections.flatMap((s) => s.nodes);
  r.blocks = nodes.length;
  const target = nodes.find((n) => n.type === 'paragraph' && /^Paragraph 5 /.test(n.metadata?.text ?? '')) ?? nodes.find((n) => n.type === 'paragraph' && (n.metadata?.text ?? '').length > 10);
  const eng = new OperationEngine(ast, parser);
  // The pieces of the copy made before every batch, timed alone.
  r.cloneAST = await time(() => { cloneAST(ast); });
  r.capturePackageSnapshot = await time(() => { parser.capturePackageSnapshot(); });
  r.serializeDocumentXml = await time(() => { parser.readDocumentXml(); });
  r.checksumAllBlocks = await time(() => { for (const n of nodes) if (n.xml) calculateNodeChecksumSync(new (require('@xmldom/xmldom').XMLSerializer)().serializeToString(n.xml)); }, 3);
  // A one-word edit, whole batch.
  r.oneWordEdit = await time(async (i) => {
    const res = await eng.executeBatch({ operations: [{ action: 'replace', target: target.id, find: i % 2 ? 'BETA' : 'beta', text: i % 2 ? 'beta' : 'BETA', occurrence: 1 }] });
    if (!res.success) throw new Error('edit failed: ' + JSON.stringify(res.errors).slice(0, 200));
  });
  r.rssAfterEditsMb = rssMb();
  // A failed batch: the edit, then an operation on a missing id; everything is rolled back.
  r.failedBatchRollback = await time(async () => {
    const res = await eng.executeBatch({ operations: [{ action: 'replace', target: target.id, find: 'gamma', text: 'GAMMA', occurrence: 1 }, { action: 'replace', target: 'no-such-node', text: 'x' }] });
    if (res.success) throw new Error('expected failure');
  }, 5);
  // 120 operations in one batch.
  const paras = ast.sections.flatMap((s) => s.nodes).filter((n) => n.type === 'paragraph' && /delta/.test(n.metadata?.text ?? '')).slice(0, 120);
  if (paras.length >= 20) {
    r.batchOps = paras.length;
    r.batch120 = await time(async (i) => {
      const res = await eng.executeBatch({ operations: paras.map((n) => ({ action: 'replace', target: n.id, find: i % 2 ? 'DELTA' : 'delta', text: i % 2 ? 'delta' : 'DELTA', occurrence: 1 })) });
      if (!res.success) throw new Error('batch failed: ' + JSON.stringify(res.errors).slice(0, 200));
    }, 3);
  }
  // Search.
  r.searchPlain = await time(async () => { await searchDocument(parser, ast, 'epsilon zeta', { limit: 50 }); }, 5);
  r.searchRegex = await time(async () => { await searchDocument(parser, ast, 'eps[a-z]+ zeta', { regex: true, limit: 50 }); }, 5);
  r.rezip = await time(() => { parser.rezip(ast); }, 3);
  r.rssEndMb = rssMb();
  // Share of a one-word edit spent on the pre-batch copy.
  r.copyShareOfEdit = +((r.cloneAST.median + r.capturePackageSnapshot.median) / r.oneWordEdit.median).toFixed(3);
  return r;
}

const results = { node: process.version, cpus: (await import('node:os')).cpus().length, cpuModel: (await import('node:os')).cpus()[0]?.model, runs: [] };
const small = await buildTextDoc(200);
const large = await buildTextDoc(10000);
for (const [label, buf] of [
  ['200 paragraphs', small],
  ['10,000 paragraphs', large],
  ['200 paragraphs + 20 MB media', withMedia(small, 20)],
  ['10,000 paragraphs + 20 MB media', withMedia(large, 20)],
]) {
  const r = await measure(label, buf);
  results.runs.push(r);
  console.log(JSON.stringify(r));
}
fs.writeFileSync(out, JSON.stringify(results, null, 1));
