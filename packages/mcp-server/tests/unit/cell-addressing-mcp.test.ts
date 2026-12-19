/**
 * Table cells and composed ids over the MCP handlers: search_content hands
 * back the cell address of a match, execute_batch accepts it as a target, and
 * compose_document says which paragraph ids a saved file will carry.
 */
import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { AdmZip } from '@attentionform/astra-engine';
import { createMcpSessionStore } from '../../../engine/src/tool-layer/lib/session-store';
import { LEAN6_HANDLERS } from '../../../engine/src/tool-layer/lib/mcp-tool-adapter';
import { handleNewDocument } from '../../../engine/src/tool-layer/tools/new-document';
import { handleComposeDocument } from '../../../engine/src/tool-layer/tools/compose-document';
import { LEAN6_DESCRIPTIONS } from '../../../engine/src/tool-layer/lib/mcp/descriptions';

const SOURCE = [
  '# Quarterly figures',
  '',
  'Opening paragraph.',
  '',
  '| Region | Revenue |',
  '| --- | --- |',
  '| North | 120 |',
  '| South | 98 |',
  '',
  'Closing paragraph.',
  '',
].join('\n');

let dir: string;
beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-cell-mcp-'));
});
afterEach(() => {
  fs.rmSync(dir, { recursive: true, force: true });
});

async function composed() {
  const store = createMcpSessionStore();
  const file = path.join(dir, 'figures.docx');
  const created = await handleNewDocument(store, { outPath: file, template: 'blank' });
  if (!created.ok) throw new Error(`new_document failed: ${JSON.stringify(created)}`);
  const result = await handleComposeDocument(store, { sessionId: created.sessionId, markdown: SOURCE });
  if (!result.ok) throw new Error(`compose failed: ${JSON.stringify(result)}`);
  return { store, file, sessionId: created.sessionId, result };
}

describe('search_content cell addresses', () => {
  it('lists the cell that holds the match on a table hit, and the address edits it', async () => {
    const { store, sessionId } = await composed();
    const found = (await LEAN6_HANDLERS.search_content(store, { sessionId, query: 'South' })) as {
      ok: boolean;
      matches: Array<{ id: string; cell?: string }>;
    };
    expect(found.ok).toBe(true);
    const hit = found.matches.find((m) => m.cell !== undefined);
    expect(hit).toBeDefined();
    expect(hit?.cell).toBe(`${hit?.id}:r3c1`);

    const edited = (await LEAN6_HANDLERS.execute_batch(store, {
      sessionId,
      operations: [{ action: 'replace', target: hit?.cell, text: 'South-East' }],
    })) as { ok: boolean };
    expect(edited.ok).toBe(true);
    const xml = new AdmZip(store.get(sessionId).parser.rezip()).readAsText('word/document.xml');
    expect(xml).toContain('South-East');
    expect(xml).toContain('>North<');
  });

  it('regex search reports cells too, and paragraph hits carry none', async () => {
    const { store, sessionId } = await composed();
    const found = (await LEAN6_HANDLERS.search_content(store, { sessionId, query: 'North|South', regex: true })) as {
      ok: boolean;
      matches: Array<{ id: string; preview: string; cell?: string }>;
    };
    expect(found.ok).toBe(true);
    const tableHits = found.matches.filter((m) => m.cell !== undefined);
    expect(tableHits.map((m) => m.cell)).toEqual([`${tableHits[0]?.id}:r2c1`, `${tableHits[0]?.id}:r3c1`]);

    const prose = (await LEAN6_HANDLERS.search_content(store, { sessionId, query: 'Closing' })) as {
      matches: Array<{ cell?: string }>;
    };
    expect(prose.matches.length).toBeGreaterThan(0);
    expect(prose.matches.every((m) => m.cell === undefined)).toBe(true);
  });
});

describe('tool descriptions', () => {
  it('tell the caller how to address a cell', () => {
    expect(LEAN6_DESCRIPTIONS.inspect_document).toContain('<tableId>:r<row>c<col>');
    expect(LEAN6_DESCRIPTIONS.inspect_document).toContain('1-based');
    expect(LEAN6_DESCRIPTIONS.search_content).toContain('cell');
  });
});

describe('compose_document ids', () => {
  it('returns ids that a session opened on the saved file answers to', async () => {
    const { store, file, sessionId, result } = await composed();
    expect(result.createdNodeIds.length).toBeGreaterThanOrEqual(3);
    for (const id of result.createdNodeIds) expect(id).toMatch(/^(t_)?[0-9A-F]{8}$/);
    expect(result.createdNodeIds.filter((id) => id.startsWith('t_'))).toHaveLength(1);

    const saved = (await LEAN6_HANDLERS.save_document(store, { sessionId, outPath: file })) as { ok: boolean };
    expect(saved.ok).toBe(true);
    const reopened = (await LEAN6_HANDLERS.open_document(store, { path: file })) as { ok: boolean; sessionId: string };
    expect(reopened.ok).toBe(true);
    const nodes = store.get(reopened.sessionId)!.ast.sections.flatMap((s) => s.nodes);
    for (const id of result.createdNodeIds) expect(nodes.map((n) => n.id)).toContain(id);
    // Same order as the document: the first id is the heading.
    expect(String(nodes.find((n) => n.id === result.createdNodeIds[0])?.metadata.text)).toBe('Quarterly figures');
  });
});
