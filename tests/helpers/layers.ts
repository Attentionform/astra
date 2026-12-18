/**
 * Runs one list of operations on a new blank document through every layer that takes operations, and returns the body each one saved (D4).
 * The layers name the paragraphs of a blank document the same way, so the operations can anchor at 'start' and 'end' and name their own nodes.
 */
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { vi } from 'vitest';
import AdmZip from 'adm-zip';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';
import { Document } from '../../packages/engine/src/index';
import { createAstraMcpServer } from '../../packages/mcp-server/src/server';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';
import { run } from '../../packages/cli/src/cli';

/** `word/document.xml` of a saved file, without what differs between two saves of the same work. */
function body(file: string | Buffer, part = 'word/document.xml'): string {
  // Bookmark ids are reserved for the whole process, so a later layer starts higher; they are numbered here by where they first appear.
  const ids = new Map<string, number>();
  return new AdmZip(file).getEntry(part)!.getData().toString('utf8')
    .replace(/(<w:bookmark(?:Start|End) w:id=")(\d+)"/g, (_all, head: string, id: string) => {
      if (!ids.has(id)) ids.set(id, ids.size + 1);
      return `${head}${ids.get(id)}"`;
    })
    // Picture ids are counted for the whole process too, and a picture's default name holds the time it was added.
    .replace(/<(wp:docPr|pic:cNvPr) id="\d+" name="Image_\d+"/g, '<$1 id="1" name="Image"')
    .replace(/<(wp:docPr|pic:cNvPr) id="\d+" name="(Picture place \d+x\d+)"/g, '<$1 id="1" name="$2"')
    // The order of the attributes on the root (its namespace declarations) has no meaning.
    .replace(/<w:document ([^>]*)>/, (_all, attributes: string) => `<w:document ${(attributes.match(/[\w:]+="[^"]*"/g) ?? []).sort().join(' ')}>`)
    .replace(/ w(?:14:paraId|14:textId|p14:anchorId|p14:editId)="[0-9A-F]+"/g, '')
    .replace(/ w:rsid\w*="[0-9A-F]+"/g, '')
    .replace(/ w:date="[^"]*"/g, '');
}

async function viaCli(dir: string, operations: unknown[], part: string): Promise<string> {
  const file = join(dir, 'cli.docx');
  const ops = join(dir, 'ops.json');
  writeFileSync(ops, JSON.stringify(operations));
  const said: string[] = [];
  const keep = (...a: unknown[]): boolean => { said.push(a.map(String).join(' ')); return true; };
  const spies = [vi.spyOn(console, 'log').mockImplementation(keep), vi.spyOn(console, 'error').mockImplementation(keep),
    vi.spyOn(process.stdout, 'write').mockImplementation(keep as never), vi.spyOn(process.stderr, 'write').mockImplementation(keep as never)];
  try {
    if (await run(['create', file]) !== 0) throw new Error(`cli create: ${said.join('\n')}`);
    if (await run(['batch', file, ops]) !== 0) throw new Error(`cli batch: ${said.join('\n')}`);
  } finally {
    for (const spy of spies) spy.mockRestore();
  }
  return body(file, part);
}

async function viaMcp(dir: string, operations: unknown[], part: string): Promise<string> {
  const server = createAstraMcpServer(createMcpSessionStore());
  const [a, b] = InMemoryTransport.createLinkedPair();
  const client = new Client({ name: 'layers', version: '1' });
  await Promise.all([server.connect(a), client.connect(b)]);
  const call = async (name: string, args: Record<string, unknown>): Promise<any> => {
    const res = await client.callTool({ name, arguments: args });
    const text = (res.content as Array<{ text: string }>)[0].text;
    let parsed: any;
    try { parsed = JSON.parse(text); } catch { parsed = { text }; }
    if (res.isError === true || parsed?.ok === false) throw new Error(`mcp ${name}: ${text}`);
    return parsed;
  };
  try {
    const { sessionId } = await call('new_document', { outPath: join(dir, 'mcp.docx') });
    await call('execute_batch', { sessionId, operations });
    await call('save_document', { sessionId });
    await call('close_document', { sessionId });
  } finally {
    await client.close();
  }
  return body(join(dir, 'mcp.docx'), part);
}

async function viaToolkit(dir: string, operations: unknown[], part: string): Promise<string> {
  const kit = createAgentToolkit({ roots: [dir], profile: 'full' });
  const call = async (name: string, args: Record<string, unknown>): Promise<any> => {
    const r = await kit.call(name, args);
    if (!r.ok) throw new Error(`toolkit ${name}: ${JSON.stringify(r.error)}`);
    return r.result;
  };
  const { sessionId } = await call('new_document', { outPath: 'kit.docx' });
  await call('execute_batch', { sessionId, operations });
  await call('save_document', { sessionId });
  await call('close_document', { sessionId });
  return body(join(dir, 'kit.docx'), part);
}

async function viaDocument(operations: unknown[], part: string): Promise<string> {
  const doc = await Document.create();
  const result = await doc.batch(operations as never);
  if (!result.success) throw new Error(`document: ${JSON.stringify(result.errors)}`);
  return body(await doc.toBuffer(), part);
}

export async function inEveryLayer(operations: unknown[], part = 'word/document.xml'): Promise<{ cli: string; mcp: string; toolkit: string; document: string }> {
  const dir = mkdtempSync(join(tmpdir(), 'astra-layers-'));
  const before = process.env.ASTRA_EXTRA_DOC_ROOTS;
  process.env.ASTRA_EXTRA_DOC_ROOTS = dir;
  try {
    return {
      cli: await viaCli(dir, structuredClone(operations), part),
      mcp: await viaMcp(dir, structuredClone(operations), part),
      toolkit: await viaToolkit(dir, structuredClone(operations), part),
      document: await viaDocument(structuredClone(operations), part),
    };
  } finally {
    if (before === undefined) delete process.env.ASTRA_EXTRA_DOC_ROOTS;
    else process.env.ASTRA_EXTRA_DOC_ROOTS = before;
    rmSync(dir, { recursive: true, force: true });
  }
}
