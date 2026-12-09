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

/**
 * Files where Word's answer is not the earlier state but a layout Word computed again, so ASTra is not compared with
 * it. Each is checked for what must hold anyway: success, nothing left unresolved, a valid file.
 * - A ghost grid column of 5 twips in the file's own old grid (word-s11, word-s12): Word drops it, ASTra restores it.
 * - Hand-written forms that FINDINGS.md lists as broken in Word ("do not use": a widened first cell, a merge or split
 *   made of cell marks, a cell spanned by a changed property): the answer Word gives depends on how it fits the widths.
 * - A vertical merge whose continued cell still holds text (hand-h6): Word hides that text on accept; ASTra keeps it.
 */
const WORD_RELAYOUT = new Set<string>([
  'word-s11-addcol-hmerged-reject',
  'word-s12-delcol-hmerged-reject',
  'hand-h6-vmerge-accept',
  'hand-h8-coldel-gridspan-reject',
  'hand-h8-coldel-gridspan-accept',
  'hand-m1-merge-widen-reject',
  'hand-m1-merge-widen-accept',
  'hand-m2-merge-replace-accept',
  'hand-m3-split-reject',
  'hand-c1-coldel-merged-row-only-accept',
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
    const relaid = WORD_RELAYOUT.has(`${name}-${mode}`);
    it(`${mode} ${relaid ? 'leaves nothing unresolved' : "gives Word's tables and leaves nothing unresolved"}`, async () => {
      const { parser, result } = await resolve(name, operation);
      expect(result.success).toBe(true);
      const got = tablesOf(parser.readDocumentXml());
      if (!relaid) expect(got, `ASTra\n  ${show(got)}\nWord\n  ${show(expected)}`).toEqual(expected);
      expect(result.revisionResolution?.unresolved ?? []).toEqual([]);
      expect((await validateDocxBuffer(parser.rezip())).errors).toEqual([]);
    });
  }
});
