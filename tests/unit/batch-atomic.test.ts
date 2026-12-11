/**
 * A batch is all or nothing, whatever its order. With `sequential: false` a failed operation used to leave the others applied: the engine reported
 * `rollbackTriggered: false`, `Document.batch` threw but kept the edits, and MCP `execute_batch` returned an error while the session kept them at the
 * same revision (DOM-sync census, chaos soak). Now every failed batch is rolled back; `sequential: false` still runs every operation and reports every
 * failure first.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, createBlankDocxBuffer, parseBatch } from '@attentionform/astra-engine';
import { createAgentToolkit, type AgentToolkit } from '@attentionform/astra-engine/agent';
import { Document } from '../../packages/engine/src/index';
import { composeDocument } from '../../packages/engine/src/compose/markdown';

type Loose = { ok: boolean; result?: Record<string, unknown>; error?: { code: string; message: string } };
const callLoose = (toolkit: AgentToolkit, name: string, args?: unknown) => toolkit.call(name, args) as Promise<Loose>;

async function threeParagraphs() {
  const seed = new DocxParser(createBlankDocxBuffer('blank'));
  await seed.getAST();
  await composeDocument(seed, 'Alpha paragraph.\n\nBeta paragraph.\n\nGamma paragraph.\n');
  const parser = new DocxParser(seed.rezip());
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const nodes = () => ast.sections.flatMap((s) => s.nodes);
  const id = (start: string) => nodes().find((n) => String(n.metadata?.text ?? '').startsWith(start))!.id;
  const xml = () => new AdmZip(parser.rezip(ast)).readAsText('word/document.xml');
  const ids = () => nodes().map((n) => `${n.id}@${n.version}`);
  return { engine, id, xml, ids };
}

describe('a failed batch changes nothing, in either order', () => {
  for (const sequential of [true, false]) {
    it(`sequential: ${sequential}`, async () => {
      const d = await threeParagraphs();
      const xml = d.xml();
      const ids = d.ids();
      const res = await d.engine.executeBatch({
        sequential,
        operations: [
          { action: 'replace', target: d.id('Alpha'), text: 'CHANGED alpha.' },
          { action: 'insert', type: 'paragraph', anchor: d.id('Beta'), position: 'after', text: 'INSERTED.' },
          { action: 'list', operation: 'continue', target: d.id('Gamma'), listType: 'bullet' },
        ],
      });
      expect(res.success).toBe(false);
      expect(res.rollbackTriggered).toBe(true);
      expect(d.xml()).toBe(xml);
      expect(d.ids()).toEqual(ids);
    });
  }

  it('with sequential: false every failed operation is reported before the rollback', async () => {
    const d = await threeParagraphs();
    const res = await d.engine.executeBatch({
      sequential: false,
      // They run in the order of their kind (style before replace before list), not in this order.
      operations: [
        { action: 'list', operation: 'continue', target: d.id('Gamma'), listType: 'bullet' },
        { action: 'replace', target: d.id('Beta'), text: 'CHANGED beta.' },
        { action: 'style', target: 'no-such-node', bold: true },
      ],
    });
    expect(res.success).toBe(false);
    expect(res.rollbackTriggered).toBe(true);
    const failed = res.errors.filter((e) => e.operationIndex >= 0);
    // Each failure carries the index the operation has in the caller's list.
    expect(failed.find((e) => String(e.error).includes('no-such-node'))?.operationIndex).toBe(2);
    expect(failed.find((e) => /no previous list item/.test(String(e.error)))?.operationIndex).toBe(0);
    expect(d.xml()).not.toContain('CHANGED');
  });

  it('rollbackOnError is not an option any more: a batch that names it is refused', () => {
    const parsed = parseBatch({ operations: [{ action: 'replace', target: 'p1', text: 'x' }], rollbackOnError: false });
    expect(parsed.ok).toBe(false);
  });
});

describe('the surfaces keep nothing of a failed batch', () => {
  it('Document.batch throws and the document is as before', async () => {
    const doc = await Document.create({ markdown: 'Alpha paragraph.\n\nGamma paragraph.\n' });
    const hit = async (q: string): Promise<string> => String((await doc.search(q)).hits[0]!.nodeId);
    const alpha = await hit('Alpha');
    const gamma = await hit('Gamma');
    await expect(
      doc.batch(
        [
          { action: 'replace', target: alpha, text: 'CHANGED alpha.' },
          { action: 'list', operation: 'continue', target: gamma, listType: 'bullet' },
        ],
        { sequential: false },
      ),
    ).rejects.toThrow();
    expect((await doc.search('CHANGED')).total).toBe(0);
    await doc.close();
  });

  it('MCP execute_batch returns an error and the session text and revision are as before', async () => {
    const kit = createAgentToolkit({ profile: 'full' });
    const made = await callLoose(kit, 'new_document', {});
    const sessionId = String(made.result!.sessionId);
    await callLoose(kit, 'compose_document', { sessionId, markdown: 'Alpha paragraph.\n\nGamma paragraph.\n' });
    const find = async (query: string) => ((await callLoose(kit, 'search_content', { sessionId, query })).result!.matches as Array<{ id: string }>)[0]!.id;
    const alpha = await find('Alpha');
    const gamma = await find('Gamma');
    const before = await callLoose(kit, 'export_document', { sessionId, format: 'markdown' });
    const failed = await callLoose(kit, 'execute_batch', {
      sessionId,
      sequential: false,
      operations: [
        { action: 'replace', target: alpha, text: 'CHANGED alpha.' },
        { action: 'list', operation: 'continue', target: gamma, listType: 'bullet' },
      ],
    });
    expect(failed.ok).toBe(false);
    const after = await callLoose(kit, 'export_document', { sessionId, format: 'markdown' });
    expect(after.result!.content).toBe(before.result!.content);
    expect(JSON.stringify(after.result)).not.toContain('CHANGED');
    await kit.closeAll();
  });
});
