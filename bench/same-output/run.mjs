// The same jobs, run by an old and a new build, must write the same files and give the same replies.
// Usage: node run.mjs <old checkout> <new checkout> [kind]
// Each job runs twice with the old build first: what differs there is noise of the job itself and is not counted.
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import os from 'node:os';
import path from 'node:path';

const [oldRef, newRef] = process.argv.slice(2, 4).map((p) => path.resolve(p));
const only = process.argv[4];
const require_ = createRequire(path.join(oldRef, 'package.json'));
const AdmZip = require_('adm-zip');
const { DocxParser } = require_(path.join(oldRef, 'packages/engine/dist/index.js'));
const root = mkdtempSync(path.join(os.tmpdir(), 'same-'));
const env = { ...process.env, SOURCE_DATE_EPOCH: '1700000000', ASTRA_REPRODUCIBLE: '1', TZ: 'UTC' };

const walk = (dir) => readdirSync(dir, { withFileTypes: true }).flatMap((e) => (e.isDirectory() ? walk(path.join(dir, e.name)) : [path.join(dir, e.name)]));
const sha = (data) => createHash('sha256').update(data).digest('hex').slice(0, 16);

const fixtureFiles = ['tests/fixtures', 'packages/engine/tests/fixtures', 'packages/ooxml-validator/tests/fixtures']
  .flatMap((d) => (existsSync(path.join(oldRef, d)) ? walk(path.join(oldRef, d)) : []))
  .filter((f) => /\.(docx|docm)$/.test(f))
  .sort();

/** Files with faults that the save path treats in its own way. */
function special() {
  const dir = path.join(root, 'special');
  mkdirSync(dir, { recursive: true });
  const base = DocxParser.createNewDocument('blank').rezip();
  const make = (name, edit) => {
    const zip = new AdmZip(base);
    edit(zip);
    const file = path.join(dir, `${name}.docx`);
    writeFileSync(file, zip.toBuffer());
    return file;
  };
  const body = (zip, xml) => {
    const doc = zip.readAsText('word/document.xml');
    const at = doc.indexOf('<w:body>') + 8;
    zip.updateFile('word/document.xml', Buffer.from(doc.slice(0, at) + xml + doc.slice(doc.lastIndexOf('<w:sectPr'))));
  };
  const p = (text, extra = '') => `<w:p${extra}><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const w14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
  const append = (zip, name, search, replacement) => {
    const text = zip.readAsText(name);
    if (text) zip.updateFile(name, Buffer.from(text.replace(search, replacement)));
  };
  const rels = 'word/_rels/document.xml.rels';
  const macro = make('macro', (zip) => {
    zip.addFile('word/vbaProject.bin', Buffer.from('fake-vba-bytes'));
    append(zip, rels, '</Relationships>', '<Relationship Id="rMacro" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>');
    append(zip, '[Content_Types].xml', '<Default ', '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Default ');
  });
  const docm = macro.replace(/docx$/, 'docm');
  copyFileSync(macro, docm);
  rmSync(macro);
  const styled = path.join(dir, 'title-field.docx');
  {
    const zip = new AdmZip(DocxParser.createNewDocument('report').rezip());
    const own = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
    const line = (id, text, style) => `<w:p ${own} w14:paraId="${id}">${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`;
    body(zip, line('1A000001', 'The Real Title', 'Title') + line('1A000002', 'Heading', 'Heading1') + line('1A000003', 'text') + line('1A000004', 'more text'));
    append(zip, 'docProps/core.xml', /<dc:title>[^<]*<\/dc:title>|<dc:title\/>/, '<dc:title>Report</dc:title>');
    for (const entry of zip.getEntries().map((e) => e.entryName).filter((n) => /^word\/header\d*\.xml$/.test(n))) {
      append(zip, entry, '</w:hdr>', '<w:p><w:fldSimple w:instr=" STYLEREF &quot;Document Title&quot; "><w:r><w:t>old title</w:t></w:r></w:fldSimple></w:p><w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> STYLEREF "Document Title" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>old title</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:hdr>');
    }
    writeFileSync(styled, zip.toBuffer());
  }
  return [
    styled,
    docm,
    make('faults-in-several-parts', (zip) => {
      body(zip, `<w:p ${w14} w14:paraId="22222222"><w:pPr><w:spacing w:after="0"/><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>one</w:t></w:r></w:p><w:p ${w14} w14:paraId="22222222"><w:r><w:rPr><w:sz w:val="20"/><w:b/></w:rPr><w:t>two</w:t></w:r></w:p>${p('three')}`);
      append(zip, 'word/styles.xml', '<w:rPr>', '<w:rPr><w:sz w:val="22"/><w:b/>');
    }),
    make('broken-part', (zip) => {
      body(zip, p('one') + p('two'));
      zip.updateFile('word/styles.xml', Buffer.from('<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style></w:styles>'));
    }),
    make('repeated-ids', (zip) => {
      body(zip, p('one', ` ${w14} w14:paraId="11111111"`) + p('two', ` ${w14} w14:paraId="11111111"`) + p('three'));
    }),
    make('placeholder-title', (zip) => {
      body(zip, '<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>Real Title</w:t></w:r></w:p>' + p('text'));
      const core = zip.readAsText('docProps/core.xml');
      if (core) zip.updateFile('docProps/core.xml', Buffer.from(core.replace(/<dc:title>.*?<\/dc:title>|<dc:title\/>/, '<dc:title>Report</dc:title>')));
    }),
    make('old-fault', (zip) => {
      body(zip, p('one') + '<w:p><w:pPr><w:jc w:val="nonsense"/></w:pPr><w:r><w:t>two</w:t></w:r></w:p>' + p('three'));
    }),
    make('unknown-part', (zip) => {
      zip.addFile('customXml/extra.xml', Buffer.from('<?xml version="1.0"?><extra>kept</extra>'));
      body(zip, p('one') + p('two') + p('three'));
    }),
  ];
}

const markdown = '# Plan\n\nA **bold** word, a [link](https://example.com) and `code`.\n\n- one\n- two\n\n1. first\n2. second\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\n> quoted\n\n## Next\n\nA footnote.[^1]\n\n[^1]: The note.\n';

async function operations(file) {
  let ids = [];
  try {
    const parser = new DocxParser(readFileSync(file));
    ids = (await parser.getAST()).sections.flatMap((section) => section.nodes).filter((node) => node.type === 'paragraph').map((node) => node.id);
  } catch {
    /* a file that cannot be opened gets the same operations; both builds must refuse it the same way */
  }
  const first = ids[0] ?? '00000000';
  const middle = ids[Math.floor(ids.length / 2)] ?? first;
  return {
    plain: [
      { action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'Added at the end' },
      { action: 'insert', type: 'table', anchor: 'end', position: 'after', rows: [['H1', 'H2'], ['a', 'b']] },
      { action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'Footer text' },
    ],
    targeted: [
      { action: 'replace', target: first, text: 'Replaced first paragraph' },
      { action: 'footnote', anchor: middle, text: 'A new note' },
      { action: 'comment', operation: 'insert', target: middle, text: 'A new comment' },
      { action: 'insert', type: 'paragraph', anchor: middle, position: 'after', text: 'After the middle' },
    ],
    tracked: [{ action: 'replace', target: middle, text: 'tracked words', trackChanges: true }],
  };
}

// -- jobs --------------------------------------------------------------------------------------

const cliJobs = [];
const cli = (name, files, steps, more = {}) => cliJobs.push({ name, files, steps, ...more });

const templates = ['blank', 'report', 'memo', 'letter', 'proposal', 'invoice', 'technical-spec', 'research-paper', 'research-paper-two-column', 'novel', 'newsletter'];
for (const t of templates) cli(`create ${t}`, {}, [['create', 'out.docx', '--template', t]]);
cli('create from markdown', { 'in.md': markdown }, [['create', 'out.docx', '--from-md', 'in.md']]);
cli('create report from markdown', { 'in.md': markdown }, [['create', 'out.docx', '--template', 'report', '--from-md', 'in.md']]);
cli('import markdown', { 'in.md': markdown }, [['import', 'in.md', '-o', 'out.docx']]);

const documents = [...fixtureFiles, ...special()];
for (const [i, file] of documents.entries()) {
  const name = path.relative(file.startsWith(oldRef) ? oldRef : root, file);
  const ext = path.extname(file);
  const ops = await operations(file);
  const files = { [`in${ext}`]: file, 'in.md': markdown, 'plain.json': JSON.stringify(ops.plain), 'targeted.json': JSON.stringify(ops.targeted), 'tracked.json': JSON.stringify(ops.tracked) };
  const out = `out${ext}`;
  cli(`batch plain ${name}`, files, [['batch', `in${ext}`, 'plain.json', '--out', out], ['validate', out]]);
  cli(`batch targeted ${name}`, files, [['batch', `in${ext}`, 'targeted.json', '--out', out]]);
  cli(`compose ${name}`, files, [['compose', `in${ext}`, 'in.md', '--out', out]]);
  cli(`read ${name}`, files, [['inspect', `in${ext}`, '--fidelity', 'outline'], ['inspect', `in${ext}`], ['inspect', `in${ext}`, '--fidelity', 'standard'], ['search', `in${ext}`, 'the']]);
  cli(`export markdown ${name}`, files, [['export', `in${ext}`, '--format', 'markdown', '-o', 'out.md']]);
  cli(`export html ${name}`, files, [['export', `in${ext}`, '--format', 'html', '-o', 'out.html']]);
  const special_ = !file.startsWith(oldRef);
  if (special_ || i % 4 === 0) {
    cli(`batch tracked in place ${name}`, files, [['batch', `in${ext}`, 'tracked.json']]);
    cli(`batch no-validate ${name}`, files, [['batch', `in${ext}`, 'plain.json', '--no-validate', '--out', out]]);
    cli(`batch dry-run ${name}`, files, [['batch', `in${ext}`, 'plain.json', '--dry-run']]);
    cli(`batch stream ${name}`, files, [['batch', `in${ext}`, '-', '--stream', '--on-error', 'continue']], { input: `${JSON.stringify({ operations: ops.plain })}\n${JSON.stringify({ operations: ops.targeted })}\n` });
    cli(`batch no-history ${name}`, files, [['batch', `in${ext}`, 'plain.json', '--no-history', '--out', out]]);
  }
  if (special_) {
    const clear = { ...files, 'clear.json': JSON.stringify([{ action: 'clearDoc' }]) };
    cli(`batch clear ${name}`, clear, [['batch', `in${ext}`, 'clear.json', '--out', out, '--backup']]);
    cli(`history around a batch ${name}`, files, [['history', `in${ext}`, '--init'], ['batch', `in${ext}`, 'targeted.json'], ['batch', `in${ext}`, 'plain.json'], ['history', `in${ext}`]]);
    cli(`batch with the clock by variable ${name}`, files, [['batch', `in${ext}`, 'plain.json', '--out', out]], { env: { ...env, ASTRA_REPRODUCIBLE: '', ASTRA_NO_REPRODUCIBLE: '1' } });
    cli(`batch stream with an author ${name}`, files, [['batch', `in${ext}`, '-', '--stream', '--author', 'A. Writer']], { input: `${JSON.stringify({ operations: ops.plain })}\n` });
    cli(`batch with an author ${name}`, files, [['batch', `in${ext}`, 'targeted.json', '--author', 'A. Writer', '--out', out]]);
    cli(`batch strict ${name}`, files, [['batch', `in${ext}`, 'targeted.json', '--strict', '--out', out]]);
    cli(`batch stream strict ${name}`, files, [['batch', `in${ext}`, '-', '--stream', '--strict']], { input: `${JSON.stringify({ operations: ops.plain })}\n` });
    cli(`batch not reproducible ${name}`, files, [['batch', `in${ext}`, 'plain.json', '--no-reproducible', '--out', out]]);
    cli(`compose not reproducible ${name}`, files, [['compose', `in${ext}`, 'in.md', '--out', out]], { env: { ...env, ASTRA_REPRODUCIBLE: '', ASTRA_NO_REPRODUCIBLE: '1' } });
    cli(`batch to a plain name ${name}`, files, [['batch', `in${ext}`, 'plain.json', '--allow-macros', '--out', 'plain-name.docx', '--backup']]);
    cli(`batch macros kept ${name}`, files, [['batch', `in${ext}`, 'plain.json', '--allow-macros', '--out', out]]);
    cli(`create from this template ${name}`, files, [['create', 'made.docx', '--template', `in${ext}`]]);
  }
}

const clean = (text, dir, ref) => text
  .split(dir).join('<dir>')
  .split(ref).join('<ref>')
  .replace(/[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/g, '<uuid>')
  // Wall-clock times and git commit names differ between any two runs. The pinned date stays.
  .replace(/\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(\.\d+)?(Z|[+-]\d\d:\d\d)/g, (time) => (Math.abs(new Date(time).getTime() - Date.now()) < 86400000 ? '<now>' : time))
  .replace(/\b[0-9a-f]{40}\b/g, '<commit>');

/** An XML part without its wall-clock times: the rest of the part is still compared when the run uses the clock. */
/** A time within a day of this run. */
const isNow = (time) => Math.abs(new Date(time).getTime() - Date.now()) < 86400000;

function partHash(name, data, random) {
  if (!/\.(xml|rels)$/.test(name)) return sha(data);
  let text = data.toString('utf8').replace(/\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(\.\d+)?(Z|[+-]\d\d:\d\d)/g, (time) => (isNow(time) ? '<now>' : time));
  // A run without pinned output draws new ids: they are numbered in the order in which they appear, so that repeats still show.
  if (random) {
    const seen = new Map();
    text = text.replace(/(\b(?:w14:paraId|w14:textId|w16cid:paraId|w16cid:durableId|w15:paraId|w15:paraIdParent)=")([0-9A-F]{8})"/g, (_, head, id) => {
      if (!seen.has(id)) seen.set(id, seen.size + 1);
      return `${head}id${seen.get(id)}"`;
    });
  }
  return sha(text);
}

/** Every file left in the folder, part by part for a package. Hidden folders (history) are read through the `history` command. */
function contents(dir, random) {
  const parts = {};
  for (const file of walk(dir)) {
    const name = path.relative(dir, file);
    if (name.split(path.sep).some((s) => s.startsWith('.'))) continue;
    if (/\.(docx|docm)$/.test(name)) {
      try {
        for (const entry of new AdmZip(file).getEntries()) {
          if (entry.isDirectory) continue;
          parts[`${name}!${entry.entryName}`] = partHash(entry.entryName, entry.getData(), random);
          parts[`${name}!${entry.entryName} time in the archive`] = isNow(entry.header.time) ? '<now>' : new Date(entry.header.time).toISOString();
        }
        continue;
      } catch {
        /* not a zip: compared as bytes */
      }
    }
    parts[name] = sha(readFileSync(file));
  }
  return parts;
}

function folder(job) {
  const dir = path.join(root, 'job');
  rmSync(dir, { recursive: true, force: true });
  mkdirSync(dir, { recursive: true });
  for (const [name, value] of Object.entries(job.files)) {
    if (name.startsWith('in.') && name !== 'in.md') copyFileSync(value, path.join(dir, name));
    else writeFileSync(path.join(dir, name), value);
  }
  return dir;
}

function runCli(job, ref) {
  const dir = folder(job);
  const result = {};
  job.steps.forEach((args, i) => {
    const r = spawnSync(process.execPath, [path.join(ref, 'packages/cli/dist/cli.js'), ...args], { cwd: dir, env: job.env ?? env, input: job.input, encoding: 'utf8', maxBuffer: 1 << 28, timeout: 300000 });
    result[`step ${i} exit`] = String(r.status);
    const stdout = clean(r.stdout ?? '', dir, ref);
    // A history list names its commits by short hashes, which differ between any two runs.
    result[`step ${i} stdout`] = args[0] === 'history' ? stdout.replace(/\b[0-9a-f]{7,12}\b/g, '<commit>') : stdout;
    result[`step ${i} stderr`] = clean(r.stderr ?? '', dir, ref);
  });
  return { ...result, ...contents(dir, job.env !== undefined || job.steps.some((args) => args.includes('--no-reproducible'))) };
}

const differing = (a, b) => [...new Set([...Object.keys(a), ...Object.keys(b)])].filter((k) => a[k] !== b[k]);

let failed = 0;
let noisy = 0;
let count = 0;
// A command that fails on every document compares equal and proves nothing: every kind of job has to work somewhere.
const worked = new Map();
const succeeded = (result) => Object.entries(result).every(([k, v]) => (/^step \d+ exit$/.test(k) ? v === '0' : !(/^call /.test(k) && /"ok":\s*false|MCP error/.test(v))));
async function compare(name, run) {
  if (only && !name.includes(only)) return;
  count++;
  const first = await run(oldRef);
  const again = await run(oldRef);
  const after = await run(newRef);
  const kind = name.replace(/ [^ ]+\.doc[xm]$/, '');
  worked.set(kind, (worked.get(kind) ?? 0) + (succeeded(first) ? 1 : 0));
  const noise = new Set(differing(first, again));
  if (noise.size) {
    noisy++;
    console.log(`NOISE ${name}: ${[...noise].slice(0, 6).join(', ')}`);
    for (const k of [...noise].slice(0, 2)) {
      const [a, b] = [String(first[k]), String(again[k])];
      let at = 0;
      while (at < a.length && a[at] === b[at]) at++;
      console.log(`  first: ${a.slice(Math.max(0, at - 80), at + 80)}\n  again: ${b.slice(Math.max(0, at - 80), at + 80)}`);
    }
  }
  const changed = differing(first, after).filter((k) => !noise.has(k));
  if (changed.length) {
    failed++;
    console.log(`DIFFERENT ${name}: ${changed.slice(0, 8).join(', ')}`);
    // Export is meant to differ only where a document has a text box.
    const source = documents.find((f) => name.endsWith(path.basename(f)));
    if (name.startsWith('export') && source) console.log(`  text box in source: ${new AdmZip(source).getEntries().some((e) => /\.xml$/.test(e.entryName) && e.getData().includes('txbxContent'))}`);
    for (const k of changed.slice(0, 3)) console.log(`  old: ${String(first[k]).slice(0, 300)}\n  new: ${String(after[k]).slice(0, 300)}`);
  }
}

if (process.env.KIND !== 'mcp') for (const job of cliJobs) await compare(job.name, async (ref) => runCli(job, ref));

// -- MCP server ----------------------------------------------------------------------------------

async function server(ref) {
  const { Client } = require_('@modelcontextprotocol/sdk/client/index.js');
  const { StdioClientTransport } = require_('@modelcontextprotocol/sdk/client/stdio.js');
  const dir = path.join(root, 'job');
  mkdirSync(dir, { recursive: true });
  const client = new Client({ name: 'same', version: '0' });
  await client.connect(new StdioClientTransport({ command: process.execPath, args: [path.join(ref, 'packages/mcp-server/dist/index.js'), '--allowed-dir', dir], env, stderr: 'ignore' }));
  return client;
}

async function runMcp(ref, job) {
  const dir = folder(job);
  const client = await server(ref);
  const result = {};
  let sessionId;
  try {
    let i = 0;
    for (const [tool, build] of job.calls) {
      const args = build(dir, sessionId);
      const reply = await client.callTool({ name: tool, arguments: args }, undefined, { timeout: 300000 });
      const text = reply.content?.[0]?.text ?? '';
      try {
        sessionId = JSON.parse(text).sessionId ?? sessionId;
      } catch {
        /* a reply that is not JSON is compared as text */
      }
      const without = sessionId ? text.split(sessionId).join('<session>') : text;
      result[`call ${i++} ${tool}`] = clean(without, dir, ref);
    }
  } finally {
    await client.close();
  }
  return { ...result, ...contents(dir) };
}

if (process.env.KIND !== 'cli') {
  for (const file of documents) {
    const name = path.relative(file.startsWith(oldRef) ? oldRef : root, file);
    const ext = path.extname(file);
    const ops = await operations(file);
    const files = { [`in${ext}`]: file };
    const open = ['open_document', (dir) => ({ path: path.join(dir, `in${ext}`), summaryOnly: true })];
    const save = (out, more = {}) => ['save_document', (dir, sessionId) => ({ sessionId, outPath: path.join(dir, out), ...more })];
    const batch = (operations_) => ['execute_batch', (_, sessionId) => ({ sessionId, operations: operations_ })];
    await compare(`mcp edit and save ${name}`, (ref) => runMcp(ref, { files, calls: [open, batch(ops.plain), save(`out${ext}`), batch(ops.targeted), save(`copy${ext}`, { copy: true }), save(`again${ext}`)] }));
    if (!file.startsWith(oldRef)) await compare(`mcp strict save and copy ${name}`, (ref) => runMcp(ref, { files, calls: [open, batch(ops.targeted), save(`strict${ext}`, { strict: true }), save(`copy${ext}`, { copy: true, strict: true }), batch(ops.plain), save(`after${ext}`)] }));
    await compare(`mcp compose and save ${name}`, (ref) => runMcp(ref, { files, calls: [open, ['compose_document', (_, sessionId) => ({ sessionId, markdown })], save(`out${ext}`)] }));
  }
  for (const t of templates) {
    await compare(`mcp new ${t}`, (ref) => runMcp(ref, { files: {}, calls: [['new_document', (dir) => ({ template: t, outPath: path.join(dir, 'out.docx') })]] }));
  }
}

console.log(`${count} jobs, ${failed} different, ${noisy} with noise`);
const never = [...worked].filter(([, n]) => n === 0).map(([kind]) => kind);
if (never.length) console.log(`NEVER WORKED: ${never.join('; ')}`);
if (failed || (never.length && !only)) process.exit(1);
