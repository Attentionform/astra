// S0: builds the documents that the measurements open, once, with the measured build.
import { mkdirSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import path from 'node:path';
import { crc32, deflateSync } from 'node:zlib';

const [ref, out] = process.argv.slice(2).map((p) => path.resolve(p));
const scale = Number(process.env.SCALE ?? 1);
const n = (x) => Math.max(1, Math.round(x * scale));
const { Document } = createRequire(path.join(ref, 'package.json'))(path.join(ref, 'packages/engine/dist/index.js'));
mkdirSync(out, { recursive: true });

const words = (count) => Array.from({ length: count }, (_, i) => `Paragraph ${i} holds a few ordinary words.`).join('\n\n');
const idsOf = (doc) => doc.ast.sections.flatMap((s) => s.nodes).filter((node) => node.type === 'paragraph').map((node) => node.id);

async function batches(doc, operations) {
  for (let i = 0; i < operations.length; i += 500) await doc.batch(operations.slice(i, i + 500));
}

function png(width, height, seed) {
  let x = seed * 2654435761 >>> 0 || 1;
  const raw = Buffer.alloc((width * 3 + 1) * height);
  for (let i = 0; i < raw.length; i++) {
    x ^= x << 13; x >>>= 0; x ^= x >>> 17; x ^= x << 5; x >>>= 0;
    raw[i] = i % (width * 3 + 1) === 0 ? 0 : x & 255;
  }
  const chunk = (type, data) => {
    const body = Buffer.concat([Buffer.from(type), data]);
    const head = Buffer.alloc(4); head.writeUInt32BE(data.length);
    const tail = Buffer.alloc(4); tail.writeUInt32BE(crc32(body));
    return Buffer.concat([head, body, tail]);
  };
  const header = Buffer.alloc(13); header.writeUInt32BE(width, 0); header.writeUInt32BE(height, 4); header[8] = 8; header[9] = 2;
  return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk('IHDR', header), chunk('IDAT', deflateSync(raw)), chunk('IEND', Buffer.alloc(0))]);
}

const only = process.env.ONLY?.split(',');

async function build(name, markdown, more = async () => {}) {
  if (only && !only.includes(name)) return;
  const doc = await Document.create({ markdown });
  await more(doc);
  const bytes = await doc.toBuffer();
  const reopened = await Document.open(bytes);
  const nodes = reopened.ast.sections.flatMap((s) => s.nodes);
  let targets = idsOf(reopened);
  if (name === 'tables') {
    targets = nodes.filter((node) => node.type === 'table').flatMap((t) => Array.from({ length: 25 }, (_, i) => `${t.id}:r${Math.floor(i / 5) + 1}c${(i % 5) + 1}`));
  }
  writeFileSync(path.join(out, `${name}.docx`), bytes);
  writeFileSync(path.join(out, `${name}.json`), JSON.stringify({ targets }));
  console.log(`${name}\t${(bytes.length / 1024).toFixed(0)} KB\t${nodes.length} blocks\t${reopened.ast.sections.length} sections\t${targets.length} targets`);
}

const furnish = async (doc) => {
  await doc.batch([
    { action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Header' },
    { action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'Footer' },
    { action: 'footnote', anchor: idsOf(doc)[0], text: 'A note' },
  ]);
};

await build('p1k', words(n(1000)), furnish);
await build('p10k', words(n(10000)), furnish);

const table = (t) => ['| Item | Owner | Start | End | State |', '|---|---|---|---|---|', ...Array.from({ length: 4 }, (_, r) => `| Task ${t}.${r} | Ana | May | June | open |`)].join('\n');
await build('tables', Array.from({ length: n(200) }, (_, t) => `Table ${t}.\n\n${table(t)}`).join('\n\n'));

await build('pictures', words(n(500)), async (doc) => {
  const ids = idsOf(doc);
  await batches(doc, Array.from({ length: n(200) }, (_, i) => ({
    action: 'image', operation: 'insert', anchor: ids[(i * 2) % ids.length], position: 'after',
    fileData: png(200, 170, i + 1).toString('base64'), width: '40mm', altText: `Picture ${i}`,
  })));
});

await build('tracked', words(n(2000)), async (doc) => {
  const ids = idsOf(doc);
  await batches(doc, ids.filter((_, i) => i % 2 === 0).map((target) => ({ action: 'replace', target, text: 'tracked words', trackChanges: true })));
});

await build('notes', words(n(2000)), async (doc) => {
  const ids = idsOf(doc);
  await batches(doc, Array.from({ length: n(500) }, (_, i) => ({ action: 'footnote', anchor: ids[(i * 4) % ids.length], text: `Note ${i}`, label: `fn:n${i}` })));
  await batches(doc, Array.from({ length: n(200) }, (_, i) => ({ action: 'field', operation: 'insertRef', anchor: ids[(i * 4 + 1) % ids.length], kind: 'fn', label: `n${i}` })));
});

await build('sections', words(n(2000)), async (doc) => {
  const ids = idsOf(doc);
  await furnish(doc);
  await batches(doc, Array.from({ length: n(10) }, (_, i) => ({ action: 'insert', type: 'sectionBreak', anchor: ids[Math.floor(((i + 0.5) * ids.length) / n(10))], position: 'after' })));
});
