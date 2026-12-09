import { describe, it, expect } from 'vitest';
import { DocxParser, OperationEngine } from '@attentionform/astra-engine';

async function blank() {
  const parser = DocxParser.createNewDocument('blank');
  const ast = await parser.getAST();
  return { parser, ast, placeholder: ast.sections[0].nodes[0].id };
}
const texts = (ast: Awaited<ReturnType<typeof blank>>['ast']) => ast.sections.flatMap((s) => s.nodes).map((n) => (n.xml as Element).textContent ?? '');

describe('an anchor that names the placeholder removed by a cover page', () => {
  it('leads to where the placeholder was, and the result says so', async () => {
    const { parser, ast, placeholder } = await blank();
    const engine = new OperationEngine(ast, parser);
    const cover = await engine.executeBatch({ operations: [{ action: 'coverPage', title: 'Annual report' }] } as never);
    expect(cover.success, JSON.stringify(cover.errors)).toBe(true);
    expect(ast.sections.flatMap((s) => s.nodes).some((n) => n.id === placeholder)).toBe(false);
    const later = await engine.executeBatch({ operations: [{ action: 'insert', type: 'paragraph', anchor: placeholder, position: 'after', text: 'After the cover' }] } as never);
    expect(later.success, JSON.stringify(later.errors)).toBe(true);
    expect(texts(ast).at(-1)).toBe('After the cover');
    expect(later.warnings.join(' ')).toContain(placeholder);
  });

  it('does the same inside one batch, and for several operations in a row in their order', async () => {
    const { parser, ast, placeholder } = await blank();
    const result = await new OperationEngine(ast, parser).executeBatch({
      operations: [
        { action: 'coverPage', title: 'Annual report' },
        { action: 'insert', type: 'paragraph', anchor: placeholder, position: 'after', text: 'One' },
        { action: 'insert', type: 'paragraph', anchor: placeholder, position: 'after', text: 'Two' },
      ],
    } as never);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    const all = texts(ast);
    expect(all.indexOf('One')).toBeGreaterThan(-1);
    expect(all.indexOf('Two')).toBeGreaterThan(all.indexOf('One'));
  });

  it('still refuses an id that never existed', async () => {
    const { parser, ast } = await blank();
    const engine = new OperationEngine(ast, parser);
    await engine.executeBatch({ operations: [{ action: 'coverPage', title: 'Annual report' }] } as never);
    const result = await engine.executeBatch({ operations: [{ action: 'insert', type: 'paragraph', anchor: 'p_no_such_node', position: 'after', text: 'x' }] } as never);
    expect(result.success).toBe(false);
  });
});
