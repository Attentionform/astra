/**
 * Accept All and Reject All on a section break and on a table of contents that Word inserted with Track Changes on
 * (tests/fixtures/tracked-sections-toc), checked against what Word gives for the same files
 * (tests/fixtures/word-tracked-sections-toc.json): the paragraphs (style and text), the section breaks and the
 * field characters must be the same, and no revision may stay in the file.
 */
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { readdirSync } from 'node:fs';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, sanitizeDocxBuffer, validateDocxBuffer } from '@attentionform/astra-engine';
import oracle from '../fixtures/word-tracked-sections-toc.json';

interface Shape { paragraphs: { style: string | null; text: string; sectionBreak: boolean }[]; sections: number; fieldBegin: number; fieldEnd: number; fieldSeparate: number }
const word = oracle as unknown as Record<string, { accept: Shape; reject: Shape }>;

function shapeOf(xml: string): Shape {
  const body = /<w:body>([\s\S]*)<\/w:body>/.exec(xml)![1];
  const paragraphs = [...body.matchAll(/<w:p(?: [^>]*)?>([\s\S]*?)<\/w:p>|<w:p(?: [^>]*)?\/>/g)].map((m) => {
    const inner = m[1] ?? '';
    return {
      style: /<w:pStyle w:val="([^"]*)"/.exec(inner)?.[1] ?? null,
      text: [...inner.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((t) => t[1]).join(''),
      sectionBreak: inner.includes('<w:pPr>') && inner.split('</w:pPr>')[0].includes('<w:sectPr'),
    };
  });
  const count = (re: RegExp) => (body.match(re) ?? []).length;
  return {
    paragraphs,
    sections: count(/<w:sectPr[ >]/g),
    fieldBegin: count(/fldCharType="begin"/g),
    fieldEnd: count(/fldCharType="end"/g),
    fieldSeparate: count(/fldCharType="separate"/g),
  };
}

async function resolve(name: string, operation: 'acceptAll' | 'rejectAll') {
  const parser = new DocxParser(readFileSync(new URL(`../fixtures/tracked-sections-toc/${name}.docx`, import.meta.url)));
  const ast = await parser.getAST();
  const result = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'trackedChange', operation }] });
  return { parser, result };
}

describe.each(Object.keys(word))('Word-written %s', (name) => {
  for (const [mode, operation] of [['accept', 'acceptAll'], ['reject', 'rejectAll']] as const) {
    it(`${mode} gives Word's paragraphs, sections and fields and leaves nothing unresolved`, async () => {
      const { parser, result } = await resolve(name, operation);
      expect(result.success, JSON.stringify(result.errors)).toBe(true);
      expect(result.revisionResolution?.unresolved ?? []).toEqual([]);
      const xml = parser.readDocumentXml();
      expect(xml).not.toMatch(/<w:(?:ins|del)[ >]/);
      expect(shapeOf(xml)).toEqual(word[name][mode]);
      expect((await validateDocxBuffer(parser.rezip())).errors).toEqual([]);
    });
  }
});

describe('sanitize with acceptAllRevisions on every file Word wrote with tracked tables, sections or a table of contents', () => {
  const dirs = ['tracked-tables', 'tracked-sections-toc'];
  for (const dir of dirs) {
    for (const file of readdirSync(new URL(`../fixtures/${dir}/`, import.meta.url)).filter((f) => f.endsWith('.docx'))) {
      it(`${dir}/${file} leaves no revision and stays valid`, async () => {
        const input = readFileSync(new URL(`../fixtures/${dir}/${file}`, import.meta.url));
        const result = sanitizeDocxBuffer(input, { acceptAllRevisions: true } as never) as unknown as { buffer?: Buffer };
        const buffer = Buffer.isBuffer(result) ? result : result.buffer!;
        const xml = new AdmZip(buffer).readAsText('word/document.xml');
        expect(xml).not.toMatch(/<w:(?:ins|del|cellIns|cellDel|cellMerge|tblGridChange|trPrChange|tcPrChange|sectPrChange)[ >/]/);
        expect((await validateDocxBuffer(buffer)).errors).toEqual([]);
      });
    }
  }
});
