import { describe, expect, it, beforeEach, afterEach } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { createAstraMcpServer } from '../../packages/mcp-server/src/server';
import { mcpError, mcpErrorFrom, showHostPathsInErrors } from '../../packages/engine/src/tool-layer/lib/mcp/errors';
import { createMcpSessionStore, getMcpAllowedRoots, validateDocPath } from '../../packages/engine/src/tool-layer/lib/session-store';
import { handleNewDocument } from '../../packages/engine/src/tool-layer/tools/new-document';
import { mapExportError, validateExportTarget } from '../../packages/engine/src/tool-layer/tools/export';
import { redactHostPaths } from '../../packages/engine/src/sandbox/paths';

/**
 * The folders a person allowed are named to the assistant, with the home folder written as `~`, so that it can say where it may work
 * without the account name going into the chat. The assistant may write a path the same way.
 */
describe.skipIf(process.platform === 'win32')('allowed folders in messages', () => {
  const before = { HOME: process.env.HOME, roots: process.env.ASTRA_EXTRA_DOC_ROOTS };
  let home: string;

  beforeEach(() => {
    home = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'astra-home-')));
    for (const dir of ['My Documents', 'Desktop', 'Secret']) fs.mkdirSync(path.join(home, dir));
    process.env.HOME = home;
    process.env.ASTRA_EXTRA_DOC_ROOTS = ['~/My Documents', path.join(home, 'Desktop')].join(path.delimiter);
  });

  afterEach(() => {
    showHostPathsInErrors(false);
    process.env.HOME = before.HOME;
    if (before.roots === undefined) delete process.env.ASTRA_EXTRA_DOC_ROOTS;
    else process.env.ASTRA_EXTRA_DOC_ROOTS = before.roots;
    fs.rmSync(home, { recursive: true, force: true });
  });

  const refusal = (file: string) => {
    try {
      validateDocPath(file);
    } catch (err) {
      return mcpErrorFrom(err, 'E_IO', 'none');
    }
    throw new Error(`${file} was not refused`);
  };

  it('reads ~ in a folder the server was given and in a path a tool was given', () => {
    expect(getMcpAllowedRoots()).toEqual([path.join(home, 'My Documents'), path.join(home, 'Desktop')]);
    expect(validateDocPath('~/My Documents/a.docx')).toBe(path.join(home, 'My Documents', 'a.docx'));
  });

  it('names every allowed folder with ~, and nothing else of the computer', () => {
    for (const file of ['~/Secret/a.docx', path.join(home, 'Secret', 'a.docx')]) {
      const said = refusal(file);
      expect(said.message).toBe('Document path is outside the allowed directories (~/My Documents, ~/Desktop)');
      expect(JSON.stringify(said)).not.toContain(home);
      expect(JSON.stringify(said)).not.toContain('Secret');
    }
    expect(mcpError('E_IO', `cannot read ${home}/My Documents/Old Files/a.docx`, 'x').message).toBe('cannot read ~/My Documents/Old Files/a.docx');
  });

  it('says it the same way from new_document and export', async () => {
    const made = await handleNewDocument(createMcpSessionStore(), { outPath: path.join(home, 'Secret', 'a.docx'), template: 'blank' });
    expect(made).toMatchObject({ ok: false, message: expect.stringContaining('(~/My Documents, ~/Desktop)') });
    expect(JSON.stringify(made)).not.toContain(home);
    let exported: unknown;
    try {
      validateExportTarget(path.join(home, 'Secret', 'a.pdf'), 'pdf');
    } catch (err) {
      exported = mapExportError(err);
    }
    expect(exported).toMatchObject({ message: expect.stringContaining('(~/My Documents, ~/Desktop)') });
    expect(JSON.stringify(exported)).not.toContain(home);
  });

  it('says it the same way in the remedy for a hidden folder and for "..", which name the folders in their own words', () => {
    for (const file of ['~/My Documents/.hidden/a.docx', '~/My Documents/../Secret/a.docx']) {
      const said = refusal(file);
      expect(said.remedy).toContain('inside ~/My Documents or ~/Desktop');
      expect(JSON.stringify(said)).not.toContain(home);
    }
  });

  // Every tool that takes a place, called as an assistant calls it: whichever code builds the refusal, it leaves the same way.
  it('keeps the home folder out of the refusal of every tool', async () => {
    const server = createAstraMcpServer(createMcpSessionStore());
    const [near, far] = InMemoryTransport.createLinkedPair();
    const client = new Client({ name: 'test', version: '1' });
    await Promise.all([server.connect(far), client.connect(near)]);
    const call = async (name: string, args: Record<string, unknown>) => {
      const result = (await client.callTool({ name, arguments: args })) as { isError?: boolean; content: Array<{ text: string }> };
      return { failed: result.isError === true, text: result.content[0]!.text };
    };
    const made = JSON.parse((await call('new_document', { outPath: '~/Desktop/a.docx', template: 'blank' })).text) as { sessionId: string };
    const outside = path.join(home, 'Secret', 'x');
    fs.writeFileSync(`${outside}.md`, '# x\n');
    const { sessionId } = made;
    const calls: Array<[string, Record<string, unknown>]> = [
      ['open_document', { path: `${outside}.docx` }],
      ['new_document', { outPath: `${outside}.docx`, template: 'blank' }],
      ['import_document', { sessionId, path: `${outside}.md` }],
      ['import_document', { sessionId, path: '~/Secret/x.md' }],
      ['export_document', { sessionId, format: 'html', outPath: `${outside}.html` }],
      ['export_document', { sessionId, format: 'markdown', outPath: `${outside}.md` }],
      ['save_document', { sessionId, outPath: `${outside}.docx` }],
      ['compose_document', { sessionId, markdown: '# T', allowedDir: path.join(home, 'Secret') }],
      ['visual_inspect', { sessionId, withVisual: true, outputDir: path.join(home, 'Secret') }],
    ];
    for (const [name, args] of calls) {
      const said = await call(name, args);
      expect(said.failed, `${name}: ${said.text}`).toBe(true);
      expect(said.text, name).not.toContain(home);
      expect(said.text, name).not.toContain('~/Secret');
    }
    await client.close();
  }, 60_000);

  // An assistant starts the server without a shell, so a ~ that a person wrote into its settings arrives as it is.
  it.each([
    ['astra mcp', ['packages/cli/dist/cli.js', 'mcp', '--allowed-dir', '~/My Documents']],
    ['astra-mcp-server', ['packages/mcp-server/dist/index.js', '--allowed-dir=~/My Documents']],
    ['astra --stdio-worker', ['packages/cli/dist/cli.js', '--stdio-worker', '--allowed-dir', '~/My Documents']],
  ])('%s takes a folder written from ~', (name, [program, ...args]) => {
    const file = '~/My Documents/a.docx';
    const lines =
      name === 'astra --stdio-worker'
        ? [{ id: '1', method: 'new_document', params: { outPath: file, template: 'blank' } }]
        : [
            { jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: '2025-03-26', capabilities: {}, clientInfo: { name: 't', version: '1' } } },
            { jsonrpc: '2.0', method: 'notifications/initialized' },
            { jsonrpc: '2.0', id: 2, method: 'tools/call', params: { name: 'new_document', arguments: { outPath: file, template: 'blank' } } },
          ];
    // A temporary folder of its own, so that the documents are reachable only through the folder that was named.
    const env = { ...process.env, HOME: home, TMPDIR: path.join(home, 'Secret'), ASTRA_EXTRA_DOC_ROOTS: '' };
    const ran = spawnSync(process.execPath, [path.resolve(program!), ...args], { input: lines.map((l) => `${JSON.stringify(l)}\n`).join(''), encoding: 'utf8', env, cwd: home, timeout: 60_000 });
    expect(ran.status, ran.stderr).toBe(0);
    expect(fs.existsSync(path.join(home, 'My Documents', 'a.docx')), ran.stdout).toBe(true);
  }, 90_000);

  it('shows full paths to the program that asked for them', () => {
    showHostPathsInErrors(true);
    expect(refusal('~/Secret/a.docx').message).toContain(path.join(home, 'Desktop'));
  });

  it('hides a ~ path from a caller that must learn nothing', () => {
    expect(redactHostPaths('see ~/Desktop/a.docx and ~/data/b.docx now')).toBe('see [redacted-path] and [redacted-path] now');
    expect(redactHostPaths('about ~5 pages')).toBe('about ~5 pages');
  });
});
