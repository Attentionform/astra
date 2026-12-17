/**
 * `insert` of a paragraph takes `style`, its paragraph style.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { validateBuffer } from '@attentionform/ooxml-validator';
import { DocxParser } from '../src/parser';
import { OperationEngine } from '../src/operation-engine';

async function insert(extra: Record<string, unknown>) {
  const parser = DocxParser.createNewDocument('blank');
  const result = await new OperationEngine(await parser.getAST(), parser).executeBatch({
    operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', text: 'Title words', ...extra }] as never,
  });
  return { parser, result };
}
const body = (parser: DocxParser) => new AdmZip(parser.rezip()).readAsText('word/document.xml');

describe('insert with a paragraph style', () => {
  it.each(['Heading 1', 'Heading1', 'heading 1'])('takes %s', async (style) => {
    const { parser, result } = await insert({ style });
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    expect(body(parser)).toContain('<w:pStyle w:val="Heading1"/>');
    expect((await validateBuffer(parser.rezip())).errors).toEqual([]);
  });

  it('is part of a tracked insert', async () => {
    const { parser, result } = await insert({ style: 'Heading 2', trackChanges: true });
    expect(result.success).toBe(true);
    expect(body(parser)).not.toContain('pPrChange');
    expect(body(parser)).toContain('<w:pStyle w:val="Heading2"/>');
  });

  it.each([{ style: 'No Such Style' }, { params: { style: 'Strong' } }])('refuses %j and names the paragraph styles', async (extra) => {
    const { parser, result } = await insert(extra);
    expect(result.success).toBe(false);
    expect(JSON.stringify(result.errors)).toMatch(/not a paragraph style.*Name one of its paragraph styles: .*Normal/);
    expect(body(parser)).not.toContain('Title words');
  });

  it('refuses style on a table and names tableStyle', async () => {
    const { result } = await insert({ type: 'table', style: 'Grid', rows: [['a']] });
    expect(result.success).toBe(false);
    expect(JSON.stringify(result.errors)).toContain('tableStyle');
  });
});
