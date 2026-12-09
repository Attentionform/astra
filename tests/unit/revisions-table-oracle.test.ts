/**
 * Accept All and Reject All on the tracked table changes Word itself wrote (tests/fixtures/tracked-tables), checked
 * against what Word gives for the same files (tests/fixtures/word-resolve-oracle.json: text, grid column, span and
 * vertical merge of every table). ASTra must give the same tables and leave no revision behind.
 */
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { DocxParser, OperationEngine, validateDocxBuffer } from '@attentionform/astra-engine';
import { tablesOf, type PlainCell } from '../helpers/table-oracle-shapes.mjs';
import oracle from '../fixtures/word-resolve-oracle.json';

type Expected = PlainCell[][][] | { refused: string };
const word = oracle as unknown as Record<string, { accept: Expected; reject: Expected }>;
const names = Object.keys(word).filter((n) => !n.startsWith('_'));

const show = (tables: PlainCell[][][]) => tables.map((t) => t.map((r) => r.map((c) => `${c.t || '·'}[${c.c}${c.s > 1 ? '+' + c.s : ''}${c.v ? (c.v === 'restart' ? '↓' : '|') : ''}]`).join(' ')).join('\n  ')).join('\n --\n  ');

/** Tracked cell changes (cellIns, cellDel, cellMerge and the grid and property changes that go with them): row 66. */
const CELL_LEVEL = new Set<string>([
  'hand-c1-coldel-merged-row-only-accept',
  'hand-c2-coldel-all-rows-accept',
  'hand-c3-colins-inside-span-reject',
  'hand-c4-split-pinned-reject',
  'hand-c5-split-pinned-fixed-reject',
  'hand-c6-vertical-unmerge-reject',
  'hand-h3-colins-reject',
  'hand-h4-colins-nogridchange-reject',
  'hand-h5-coldel-accept',
  'hand-h5a-coldel-marker-only-accept',
  'hand-h5b-coldel-no-paragraph-mark-accept',
  'hand-h5c-one-cell-del-accept',
  'hand-h6-vmerge-accept',
  'hand-h6-vmerge-reject',
  'hand-h8-coldel-gridspan-accept',
  'hand-h8-coldel-gridspan-reject',
  'hand-m1-merge-widen-accept',
  'hand-m1-merge-widen-reject',
  'hand-m2-merge-replace-accept',
  'hand-m2-merge-replace-reject',
  'hand-m3-split-reject',
  'hand-m5-split-by-row-reject',
  'word-s11-addcol-hmerged-reject',
  'word-s12-delcol-hmerged-reject',
]);

async function resolve(name: string, operation: 'acceptAll' | 'rejectAll') {
  const parser = new DocxParser(readFileSync(new URL(`../fixtures/tracked-tables/${name}.docx`, import.meta.url)));
  const ast = await parser.getAST();
  const result = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'trackedChange', operation }] as never });
  return { parser, result };
}

describe.each(names)('%s', (name) => {
  for (const [mode, operation] of [['accept', 'acceptAll'], ['reject', 'rejectAll']] as const) {
    const expected = word[name][mode];
    if ('refused' in expected) continue;
    const run = CELL_LEVEL.has(`${name}-${mode}`) ? it.fails : it;
    run(`${mode} gives Word's tables and leaves nothing unresolved`, async () => {
      const { parser, result } = await resolve(name, operation);
      expect(result.success).toBe(true);
      const got = tablesOf(parser.readDocumentXml());
      expect(got, `ASTra\n  ${show(got)}\nWord\n  ${show(expected)}`).toEqual(expected);
      expect(result.revisionResolution?.unresolved ?? []).toEqual([]);
      expect((await validateDocxBuffer(parser.rezip())).errors).toEqual([]);
    });
  }
});
