// S0: the same edits through the MCP server on standard input and output.
import { mkdtempSync } from 'node:fs';
import { copyFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { cases, docPath, ref, require_, row, sample } from './lib.mjs';
import { read, reset } from './calls.mjs';

const { Client } = require_('@modelcontextprotocol/sdk/client/index.js');
const { StdioClientTransport } = require_('@modelcontextprotocol/sdk/client/stdio.js');
const work = mkdtempSync(path.join(os.tmpdir(), 's0-mcp-'));
const log = path.join(work, 'calls.log');
reset(log);
const client = new Client({ name: 's0', version: '0' });
await client.connect(new StdioClientTransport({
  command: process.execPath,
  args: ['-r', path.join(import.meta.dirname, 'zip-hook.cjs'), path.join(ref, 'packages/mcp-server/dist/index.js'), '--allowed-dir', work],
  env: { ...process.env, S0_REF: ref, S0_LOG: log },
}));
const call = async (name, args, expectFailure = false) => {
  const reply = await client.callTool({ name, arguments: args }, undefined, { timeout: 600000 });
  const text = reply.content?.[0]?.text ?? '';
  let body;
  try { body = JSON.parse(text); } catch { body = { text }; }
  const failed = reply.isError || body.ok === false;
  if (failed !== expectFailure) throw new Error(`${name}: ${text.slice(0, 400)}`);
  return body;
};

const runs = Number(process.env.RUNS ?? 7);
let n = 0;
let sessionId;
const open = async () => {
  if (sessionId) await call('close_document', { sessionId });
  const file = path.join(work, `doc${n++}.docx`);
  await copyFile(docPath, file);
  sessionId = (await call('open_document', { path: file, summaryOnly: true })).sessionId;
  return file;
};

async function measure(name, prepare, work_, count = runs) {
  let calls = '';
  const samples = await sample(count, async () => { const state = await prepare(); reset(log); return state; }, async (state) => {
    await work_(state);
    calls = read(log);
  });
  row('mcp', name, samples, calls);
}

const first = path.join(work, 'first.docx');
await copyFile(docPath, first);
await measure('open', async () => { if (sessionId) await call('close_document', { sessionId }); sessionId = undefined; }, async () => {
  sessionId = (await call('open_document', { path: first, summaryOnly: true })).sessionId;
});
for (const [name, operations] of Object.entries(cases)) {
  const count = name.startsWith('500') ? Math.min(runs, 5) : runs;
  await measure(name, open, () => call('execute_batch', { sessionId, operations: operations() }, name.startsWith('failing')), count);
}
await measure('dry run of one replace', open, () => call('execute_batch', { sessionId, operations: cases['one replace'](), dryRun: true }));
await measure('save after one replace', async () => {
  const file = await open();
  await call('execute_batch', { sessionId, operations: cases['one replace']() });
  return file.replace(/\.docx$/, '-out.docx');
}, (out) => call('save_document', { sessionId, outPath: out }));
await client.close();
