/**
 * DOM-sync study (branch study/dom-sync only; never merged as is). With ASTRA_SYNC_CENSUS set to a folder, every batch
 * and single operation records whether the engine's block list (`DocumentAST`) still agrees with the live XML, and with
 * what a fresh read of the same package gives. It records; it never throws and never changes the result.
 *
 * Checks, after each call:
 *  - attached: every AST block's element is inside the live w:body,
 *  - missing: every w:p / w:tbl of the body (inside w:sdt and w:customXml too) is an AST block,
 *  - order: the AST lists those blocks in document order,
 *  - reread: a fresh parse of the current package has the same blocks (count, type, text) and the same ids,
 *  - rollback: a failed (or dry-run) call leaves every id and version as it was before.
 */
import fs from 'node:fs';
import path from 'node:path';
import type { DocumentAST } from '../ast';
import { DocxParser } from '../parser';
import { AdmZip } from '../adm-zip-safe';

type Census = { dir: string } | null;
let census: Census | undefined;
function enabled(): Census {
  if (census !== undefined) return census;
  const dir = process.env.ASTRA_SYNC_CENSUS;
  census = dir ? { dir } : null;
  if (census) fs.mkdirSync(dir as string, { recursive: true });
  return census;
}
export function syncCensusEnabled(): boolean {
  return enabled() !== null;
}

let busy = false; // the fresh parse runs the parser, which must not record itself

const blocksOf = (ast: DocumentAST) => ast.sections.flatMap((s) => s.nodes);
export function identityOf(ast: DocumentAST): string[] {
  return blocksOf(ast).map((n) => `${n.id}@${n.version}`);
}

function textOf(el: Element): string {
  let t = '';
  const walk = (n: Node): void => {
    for (let c = n.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) continue;
      const tag = (c as Element).tagName;
      if (tag === 'w:t') t += c.textContent ?? '';
      else if (tag === 'w:tab' && (n as Element).tagName === 'w:r') t += '\t';
      else if (tag !== 'w:delText' && tag !== 'w:instrText' && tag !== 'w:pPr' && tag !== 'w:rPr') walk(c);
    }
  };
  walk(el);
  return t;
}

function bodyBlocks(body: Element): Element[] {
  const out: Element[] = [];
  const walk = (el: Element): void => {
    for (let c = el.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) continue;
      const tag = (c as Element).tagName;
      if (tag === 'w:p' || tag === 'w:tbl') out.push(c as Element);
      else if (tag === 'w:sdt') {
        const content = Array.from((c as Element).childNodes).find((x) => x.nodeType === 1 && (x as Element).tagName === 'w:sdtContent') as Element | undefined;
        walk(content ?? (c as Element));
      } else if (tag === 'w:customXml') walk(c as Element);
    }
  };
  walk(body);
  return out;
}

const PARA_ID = /^[0-9A-F]{8}$/i;
const TABLE_ID = /^t_\d+$/;

export async function recordSyncCensus(args: {
  kind: 'batch' | 'execute';
  ast: DocumentAST;
  parser: DocxParser | undefined;
  operations: unknown[];
  success: boolean;
  rollback: boolean;
  dryRun: boolean;
  before: string[];
  notes?: string | null;
}): Promise<void> {
  const c = enabled();
  if (!c || busy) return;
  busy = true;
  const t0 = Date.now();
  const rec: Record<string, unknown> = {
    test: (globalThis as { __astraCensusTest?: string }).__astraCensusTest ?? `pid:${process.pid}`,
    kind: args.kind,
    ops: args.operations.map((o) => {
      const op = o as { action?: string; operation?: string; type?: string };
      return [op.action, op.operation ?? (op.action === 'insert' ? op.type : undefined)].filter(Boolean).join('.');
    }),
    success: args.success, rollback: args.rollback, dryRun: args.dryRun,
    problems: [] as string[],
  };
  const problems = rec.problems as string[];
  try {
    const nodes = blocksOf(args.ast).filter((n) => n.xml);
    rec.blocks = nodes.length;
    const doc = (nodes[0]?.xml as Element | undefined)?.ownerDocument;
    const body = doc ? (doc.getElementsByTagName('w:body')[0] as Element | undefined) : undefined;
    if (body) {
      let detached = 0;
      for (const n of nodes) {
        let p: Node | null = n.xml as Element;
        while (p && p !== body) p = p.parentNode;
        if (!p) detached++;
      }
      if (detached) problems.push(`attached: ${detached} block(s) detached from the body`);
      const blocks = bodyBlocks(body);
      const inAst = new Set(nodes.map((n) => n.xml as Element));
      const missing = blocks.filter((b) => !inAst.has(b));
      if (missing.length) problems.push(`missing: ${missing.length} body block(s) not in the AST (${missing[0].tagName})`);
      const domSet = new Set(blocks);
      const astOrder = nodes.map((n) => n.xml as Element).filter((e) => domSet.has(e));
      const domOrder = blocks.filter((b) => inAst.has(b));
      if (astOrder.some((e, i) => e !== domOrder[i])) problems.push('order: AST order differs from the document');
      // text of each block against its element
      let textDiff = 0; let example = '';
      for (const n of nodes) {
        if (n.type !== 'paragraph') continue;
        const live = (n.metadata as { text?: unknown } | undefined)?.text;
        if (typeof live !== 'string') continue;
        const dom = textOf(n.xml as Element);
        if (live !== dom && live.replace(/\s+/g, '') !== dom.replace(/\s+/g, '')) { textDiff++; if (!example) example = `${JSON.stringify(live.slice(0, 24))} vs ${JSON.stringify(dom.slice(0, 24))}`; }
      }
      if (textDiff) problems.push(`text: ${textDiff} paragraph(s) whose AST text differs from the element (${example})`);
    }
    // A fresh read of the current package.
    if (args.parser && body) {
      const zip = args.parser.getZipAdapter();
      const names = zip.entryNames?.() ?? [];
      if (names.length) {
        const out = new AdmZip();
        for (const name of names) {
          if (name === 'word/document.xml') continue;
          const b = zip.readBuffer?.(name);
          if (b) out.addFile(name, b);
        }
        out.addFile('word/document.xml', Buffer.from(args.parser.readDocumentXml(), 'utf8'));
        const fresh = await new DocxParser(out.toBuffer(), { allowMacros: true }).getAST();
        const a = blocksOf(args.ast);
        const b = blocksOf(fresh);
        if (a.length !== b.length) problems.push(`reread: ${a.length} blocks live, ${b.length} after a fresh read`);
        let typeDiff = 0, textDiff = 0, sessionIds = 0, tableShift = 0, paraIdDiff = 0; let ex = '';
        for (let i = 0; i < Math.min(a.length, b.length); i++) {
          if (a[i].type !== b[i].type) typeDiff++;
          const ta = String((a[i].metadata as { text?: unknown })?.text ?? '');
          const tb = String((b[i].metadata as { text?: unknown })?.text ?? '');
          if (ta.replace(/\s+/g, '') !== tb.replace(/\s+/g, '')) { textDiff++; if (!ex) ex = `${JSON.stringify(ta.slice(0, 24))} vs ${JSON.stringify(tb.slice(0, 24))}`; }
          if (a[i].id !== b[i].id) {
            // A persistent id is a paragraph id (8 hex digits) or a table position id; any other id was minted or
            // chosen in this session and is expected to change on a fresh read.
            if (TABLE_ID.test(a[i].id)) tableShift++;
            else if (PARA_ID.test(a[i].id)) paraIdDiff++;
            else sessionIds++;
          }
        }
        if (typeDiff) problems.push(`reread-type: ${typeDiff} block(s) change type on a fresh read`);
        if (textDiff) problems.push(`reread-text: ${textDiff} block(s) whose text differs on a fresh read (${ex})`);
        if (tableShift) problems.push(`reread-table-id: ${tableShift} table id(s) change on a fresh read`);
        if (paraIdDiff) problems.push(`reread-id: ${paraIdDiff} paragraph id(s) change on a fresh read`);
        rec.sessionIdsRenamed = sessionIds;
      }
    }
    if (!args.success || args.dryRun) {
      const after = identityOf(args.ast);
      if (JSON.stringify(after) !== JSON.stringify(args.before)) {
        const lost = args.before.filter((x, i) => after[i] !== x).length;
        problems.push(`rollback: ${lost} of ${args.before.length} id/version pairs differ after ${args.dryRun ? 'a dry run' : 'a failed call'}`);
      }
      if (args.notes && /re-read/i.test(args.notes)) problems.push('rollback-note: ids were re-read after the rollback');
    }
  } catch (e) {
    problems.push(`census-error: ${String((e as Error)?.message ?? e).slice(0, 120)}`);
  } finally {
    busy = false;
  }
  rec.ms = Date.now() - t0;
  try {
    fs.appendFileSync(path.join(c.dir, `census-${process.pid}.jsonl`), JSON.stringify(rec) + '\n');
  } catch { /* never fail the call */ }
}
