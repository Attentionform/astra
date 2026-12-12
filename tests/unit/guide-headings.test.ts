import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, parseStyleGuide, validateDocxBuffer } from '@attentionform/astra-engine';

const GUIDE = `# Guide

## Palette
- primary: 112233

## Typography
- fontFamily: Georgia
- heading1: C00000, bold
- heading2: 2E74B5
`;

async function styled(guide: boolean) {
  const parser = DocxParser.createNewDocument('blank');
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser, guide ? { styleGuide: parseStyleGuide(GUIDE).config } : undefined);
  const r = await engine.executeBatch({
    operations: [
      { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Title', id: 'h1' },
      { action: 'namedStyle', operation: 'apply', styleName: 'Heading 1', target: 'h1' },
      { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Sub', id: 'h2', params: { style: 'Heading 2' } },
    ],
  } as never);
  expect(r.success, JSON.stringify(r.errors)).toBe(true);
  const bytes = parser.rezip();
  const styles = new AdmZip(bytes).readAsText('word/styles.xml');
  const style = (id: string) => styles.match(new RegExp(`<w:style [^>]*w:styleId="${id}"[\\s\\S]*?</w:style>`))?.[0] ?? '';
  return { bytes, h1: style('Heading1'), h2: style('Heading2') };
}

describe('a style guide colours and sets the font of the headings it inserts', () => {
  it('writes the guide colour, weight and font into Heading 1 and Heading 2', async () => {
    const { h1, h2, bytes } = await styled(true);
    expect(h1).toContain('w:val="C00000"');
    expect(h1).toMatch(/<w:b\/>|<w:b w:val="(1|true)"/);
    expect(h1).toContain('Georgia');
    expect(h2).toContain('w:val="2E74B5"');
    // The guide names no weight for Heading 2, so the document keeps its own.
    expect(h2).not.toMatch(/<w:b w:val="(0|false)"/);
    expect((await validateDocxBuffer(bytes)).ok).toBe(true);
  });

  it('changes nothing without a guide', async () => {
    const { h1 } = await styled(false);
    expect(h1).not.toContain('C00000');
    expect(h1).not.toContain('Georgia');
  });
});
