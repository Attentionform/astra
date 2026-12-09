import { describe, it, expect } from 'vitest';
import { DocxParser, OperationEngine, parseStyleGuide } from '@attentionform/astra-engine';

const GUIDE = `# Guide

## Palette
- primary: 112233

## Tables
- headerFill: 1E3A8A
- headerText: FFFFFF
- alternatingFill: F1F5F9
- borderColor: CBD5E1
`;

async function insertTable(guide: boolean, extra: Record<string, unknown> = {}) {
  const parser = DocxParser.createNewDocument('blank');
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser, guide ? { styleGuide: parseStyleGuide(GUIDE).config } : undefined);
  const r = await engine.executeBatch({
    operations: [{ action: 'insert', type: 'table', anchor: 'end', headers: ['A', 'B'], rows: [['1', '2'], ['3', '4'], ['5', '6']], ...extra }],
  } as never);
  expect(r.success, JSON.stringify(r.errors)).toBe(true);
  const table = ast.sections.flatMap((s) => s.nodes).find((n) => n.type === 'table')!;
  const xml = (table.xml as Element);
  const rows = Array.from(xml.getElementsByTagName('w:tr'));
  const fillOf = (tr: Element) => Array.from(tr.getElementsByTagName('w:tc')).map((tc) => tc.getElementsByTagName('w:shd')[0]?.getAttribute('w:fill') ?? null);
  const textColor = (tr: Element) => tr.getElementsByTagName('w:color')[0]?.getAttribute('w:val') ?? null;
  return { fills: rows.map(fillOf), headerColor: textColor(rows[0]) };
}

describe('insert type:table follows the style guide', () => {
  it('fills the header, stripes the body and lightens header text on a dark fill', async () => {
    const t = await insertTable(true);
    expect(t.fills[0]).toEqual(['1E3A8A', '1E3A8A']);
    expect(t.fills[1]).toEqual(['F1F5F9', 'F1F5F9']);
    expect(t.fills[2]).toEqual(['FFFFFF', 'FFFFFF']);
    expect(t.fills[3]).toEqual(['F1F5F9', 'F1F5F9']);
    expect(t.headerColor).toBe('FFFFFF');
  });

  it('leaves the table plain without a guide', async () => {
    const t = await insertTable(false);
    expect(t.fills.flat().every((f) => f === null)).toBe(true);
  });

  it('lets explicit headerFill and zebraFill override the guide', async () => {
    const t = await insertTable(true, { headerFill: 'FFE699', zebraFill: 'EEEEEE' });
    expect(t.fills[0]).toEqual(['FFE699', 'FFE699']);
    expect(t.fills[1]).toEqual(['EEEEEE', 'EEEEEE']);
  });
});
