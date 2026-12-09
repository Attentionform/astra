import { describe, it, expect, afterEach } from 'vitest';
import { DocxParser, OperationEngine } from '@attentionform/astra-engine';

async function failingBatch() {
  const parser = DocxParser.createNewDocument('blank');
  const ast = await parser.getAST();
  return new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'replace', target: 'p_nothing', text: 'x' }] } as never);
}

describe('executeBatch errors', () => {
  afterEach(() => { delete process.env.ASTRA_DEBUG; });

  it('carry the message, not the stack with local file paths', async () => {
    const r = await failingBatch();
    expect(r.success).toBe(false);
    for (const e of r.errors) {
      expect(e.error).not.toMatch(/\n\s+at /);
      expect(e.error).not.toMatch(/\.(ts|js):\d+/);
    }
    expect(r.errors[0].error).toMatch(/not found/);
    expect(r.errors[0].error).not.toMatch(/^Error: /);
  });

  it('keep the stack when ASTRA_DEBUG is set', async () => {
    process.env.ASTRA_DEBUG = '1';
    const r = await failingBatch();
    expect(r.errors.some((e) => /\n\s+at /.test(e.error))).toBe(true);
  });
});
