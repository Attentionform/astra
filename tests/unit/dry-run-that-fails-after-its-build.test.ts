// A dry run whose preview fails, after the build that the preview made, is rolled back like any failed batch and changes
// nothing about a later save.
import { describe, expect, it, vi } from 'vitest';
import AdmZip from 'adm-zip';
import fs from 'node:fs';
import path from 'node:path';
import { DocxParser, OperationEngine } from '../../packages/engine/src/index';
import { Document } from '../../packages/engine/src/index';

const fail = vi.hoisted(() => ({ after: Infinity, calls: 0 }));
vi.mock('../../packages/engine/src/operations/part-paragraphs', async (original) => {
  const real = await original<typeof import('../../packages/engine/src/operations/part-paragraphs')>();
  return {
    ...real,
    snapshotPartParagraphTexts: (parser: DocxParser) => {
      if (++fail.calls > fail.after) throw new Error('no preview');
      return real.snapshotPartParagraphTexts(parser);
    },
  };
});

const saved = (parser: DocxParser) =>
  new AdmZip(parser.rezip()).getEntries().map((e) => `${e.entryName} ${e.getData().toString('base64')}`).sort();

describe('a dry run whose preview fails', () => {
  it.each(['made here', 'from Word', 'without ids'])('leaves a file %s to be saved as if it had not run', async (kind) => {
    let bytes = kind === 'from Word'
      ? fs.readFileSync(path.resolve(__dirname, '../fixtures/word-order.docx'))
      : await (await Document.create({ markdown: 'Alpha.\n\n| A | B |\n|---|---|\n| c | d |\n\nBeta.\n' })).toBuffer();
    if (kind === 'without ids') {
      const zip = new AdmZip(bytes);
      const xml = zip.readAsText('word/document.xml').replace(/\s(?:w14:paraId|w14:textId)="[0-9A-Fa-f]{8}"/g, '');
      zip.updateFile('word/document.xml', Buffer.from(xml));
      bytes = zip.toBuffer();
    }
    const open = async () => {
      const parser = new DocxParser(bytes);
      const ast = await parser.getAST();
      return { parser, ast, engine: new OperationEngine(ast, parser) };
    };
    const plain = await open();
    const tried = await open();
    fail.calls = 0;
    fail.after = 1; // the text before the batch is read; the text for the preview is not
    const result = await tried.engine.executeBatch({
      operations: [{ action: 'replace', target: 'document', find: 'a', text: 'o', all: true }],
      dryRun: true,
    } as never);
    fail.after = Infinity;
    expect(result.success).toBe(false);
    expect(result.errors[0].error).toContain('no preview');
    // The result promises the package of a dry run only when the dry run succeeded.
    expect(result.dryRunBytes).toBeUndefined();
    expect(result.preview).toBeUndefined();
    expect(saved(tried.parser)).toEqual(saved(plain.parser));
  });
});
