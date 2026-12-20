#!/usr/bin/env node
/**
 * Runs the server image and drives it as a web or mobile client would. Usage: node scripts/docker-smoke.mjs --image <name> --astra <path of an astra program that can make a .docx>
 *
 * Checks: no token means no start; the container runs as a user without rights; a wrong token is refused; a document goes up, is edited,
 * is exported to PDF with LibreOffice (so the renderer and the fonts are there), and comes back; a path from the client is refused.
 */
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';

const arg = (name) => {
  const i = process.argv.indexOf(name);
  return i > 0 ? process.argv[i + 1] : undefined;
};
const image = arg('--image');
const astra = arg('--astra');
if (!image || !astra) {
  console.error('usage: docker-smoke.mjs --image <name> --astra <astra program>');
  process.exit(2);
}
const sh = (cmd, args, opts = {}) => spawnSync(cmd, args, { encoding: 'utf8', ...opts });
const fail = (what, detail = '') => {
  console.error(`docker-smoke: FAILED at: ${what} ${detail}`);
  cleanup();
  process.exit(1);
};
const ok = (what) => console.log(`ok  ${what}`);

const token = Array.from({ length: 48 }, () => Math.floor(Math.random() * 16).toString(16)).join('');
const name = `astra-smoke-${process.pid}`;
const work = mkdtempSync(path.join(tmpdir(), 'astra-docker-smoke-'));
function cleanup() {
  sh('docker', ['rm', '-f', name]);
  rmSync(work, { recursive: true, force: true });
}

// 1. No token: the server does not start, and says why.
let r = sh('docker', ['run', '--rm', image]);
if (r.status !== 2 || !/token/.test(r.stderr)) fail('the container starts without a token', `exit ${r.status}: ${r.stderr}`);
ok('without a token the container refuses to start');

// The image is a copy of the programs, so it carries their licences too.
r = sh('docker', ['run', '--rm', '--entrypoint', 'ls', image, '/opt/astra']);
const held = r.stdout.split('\n');
const absent = ['LICENSE', 'NOTICE', 'THIRD_PARTY_NOTICES.md', 'BUN-NOTICES.md', 'LGPL-2.0.txt', 'LGPL-2.1.txt', 'BUNDLED-NOTICES.txt', 'DOTNET-LICENSE.TXT', 'THIRD-PARTY-NOTICES.TXT'].filter((f) => !held.includes(f));
if (r.status !== 0 || absent.length) fail('the image holds every licence file', `missing: ${absent.join(', ')} ${r.stderr}`);
ok('the image holds every licence file');

// 2. Start it as it should run: read-only, no capabilities, limits.
r = sh('docker', ['run', '-d', '--name', name, '-p', '127.0.0.1:0:8787', '-e', `ASTRA_SERVER_TOKEN=${token}`, '--read-only', '--tmpfs', '/work:uid=10001,mode=0700', '--tmpfs', '/tmp', '--tmpfs', '/home/astra:uid=10001',
  '--cap-drop', 'ALL', '--security-opt', 'no-new-privileges', '--memory', '2g', '--pids-limit', '512', image]);
if (r.status !== 0) fail('docker run', r.stderr);
const port = sh('docker', ['port', name, '8787/tcp']).stdout.trim().split(':').pop();
const base = `http://127.0.0.1:${port}`;
for (let i = 0; i < 60; i++) {
  try {
    if ((await fetch(`${base}/healthz`)).ok) break;
  } catch { /* not up yet */ }
  await new Promise((res) => setTimeout(res, 500));
  if (i === 59) fail('the server answers /healthz', sh('docker', ['logs', name]).stderr);
}
ok('the server answers /healthz');

const uid = sh('docker', ['exec', name, 'id', '-u']).stdout.trim();
if (uid !== '10001') fail('the container runs as a user without rights', `uid ${uid}`);
ok('the container runs as uid 10001');

const call = async (method, route, body, tokenValue = token) => {
  const res = await fetch(base + route, { method, headers: { ...(tokenValue ? { Authorization: `Bearer ${tokenValue}` } : {}), ...(body && !Buffer.isBuffer(body) ? { 'Content-Type': 'application/json' } : {}) }, body: body && !Buffer.isBuffer(body) ? JSON.stringify(body) : body });
  const bytes = Buffer.from(await res.arrayBuffer());
  let json;
  try { json = JSON.parse(bytes.toString('utf8')); } catch { /* a file */ }
  return { status: res.status, bytes, json };
};
if ((await call('GET', '/v1/tools', undefined, 'wrong')).status !== 401) fail('a wrong token is refused');
if ((await call('GET', '/v1/tools', undefined, null)).status !== 401) fail('no token is refused');
ok('a request without the right token gets 401');

// 3. A whole job.
const docx = path.join(work, 'in.docx');
r = sh(astra, ['create', docx]);
if (r.status !== 0) fail('astra create', r.stderr);
const opened = await call('POST', '/v1/documents', readFileSync(docx));
if (opened.status !== 200) fail('upload', JSON.stringify(opened.json));
const sessionId = opened.json.sessionId;
const edit = await call('POST', '/v1/tools/execute_batch', { sessionId, operations: [{ action: 'insert', type: 'paragraph', text: 'Container text.', anchor: 'end' }] });
if (edit.status !== 200) fail('edit', JSON.stringify(edit.json));
const pdf = await call('POST', '/v1/tools/export_document', { sessionId, format: 'pdf', outPath: 'out.pdf' });
if (pdf.status !== 200) fail('export to PDF (LibreOffice and fonts)', JSON.stringify(pdf.json));
const pdfFile = await call('GET', `/v1/documents/${sessionId}/files/out.pdf`);
if (pdfFile.status !== 200 || pdfFile.bytes.subarray(0, 5).toString() !== '%PDF-') fail('the PDF comes back', `status ${pdfFile.status}`);
const back = await call('GET', `/v1/documents/${sessionId}/file`);
if (back.status !== 200 || back.bytes[0] !== 0x50) fail('the document comes back');
ok('upload, edit, PDF export and download work');

// 4. A path from the client is refused.
const refused = await call('POST', '/v1/tools/export_document', { sessionId, format: 'markdown', outPath: '/etc/cron.d/x' });
if (refused.status !== 400) fail('a path from the client is refused', `status ${refused.status}`);
const withPath = await call('POST', '/v1/tools/get_stats', { sessionId, path: '/etc/passwd' });
if (withPath.status !== 403) fail('a server path parameter is refused', `status ${withPath.status}`);
ok('paths from the client are refused');

if ((await call('DELETE', `/v1/documents/${sessionId}`)).status !== 200) fail('delete the session');
cleanup();
console.log('docker-smoke: all steps passed');
