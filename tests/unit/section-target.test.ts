import { describe, it, expect } from 'vitest';
import { DocxParser, OperationEngine } from '@attentionform/astra-engine';
import { SECTION_SHAPES, sectPrsOf } from '../helpers/section-docs';

const open = async (shape: string) => {
  const parser = new DocxParser(SECTION_SHAPES[shape].build());
  const ast = await parser.getAST();
  return { parser, ast, engine: new OperationEngine(ast, parser) };
};
type Session = Awaited<ReturnType<typeof open>>;
const run = (s: Session, op: Record<string, unknown>) => s.engine.executeBatch({ operations: [op] as never });
const ok = async (s: Session, op: Record<string, unknown>) => {
  const r = await run(s, op);
  expect(r.success, JSON.stringify(r.errors)).toBe(true);
};
const sectPrs = (s: Session): Element[] => sectPrsOf(s.parser.rezip());
const colsOf = (el: Element): string | null => el.getElementsByTagName('w:cols')[0]?.getAttribute('w:num') ?? null;
const bordered = (el: Element): boolean => el.getElementsByTagName('w:pgBorders').length > 0;
const topMargin = (el: Element): string | null => el.getElementsByTagName('w:pgMar')[0]?.getAttribute('w:top') ?? null;
const idOf = (s: Session, section: number, block = 0): string => s.ast.sections[section].nodes[block].id;

describe('section settings name their section by a block of it', () => {
  it('setColumns with the id of a paragraph changes the section that holds it, and only that one', async () => {
    const s = await open('three-sections');
    await ok(s, { action: 'section', operation: 'setColumns', target: idOf(s, 1, 1), columns: 2 });
    expect(sectPrs(s).map(colsOf)).toEqual([null, '2', null]);
  });

  it('setColumns still takes a section id and a section number, and refuses two that disagree', async () => {
    const s = await open('three-sections');
    await ok(s, { action: 'section', operation: 'setColumns', target: s.ast.sections[2].id, columns: 3 });
    await ok(s, { action: 'section', operation: 'setColumns', sectionIndex: 1, columns: 2 });
    expect(sectPrs(s).map(colsOf)).toEqual(['2', null, '3']);
    const bad = await run(s, { action: 'section', operation: 'setColumns', target: idOf(s, 0), sectionIndex: 2, columns: 2 });
    expect(bad.success).toBe(false);
    expect(JSON.stringify(bad.errors)).toContain('sectionIndex');
  });

  it('refuses a target that is nothing in the document, and lists the sections', async () => {
    const s = await open('three-sections');
    const bad = await run(s, { action: 'section', operation: 'setColumns', target: 'p_nothing', columns: 2 });
    expect(bad.success).toBe(false);
    expect(JSON.stringify(bad.errors)).toMatch(/Target section not found[\s\S]*1: starts with/);
  });

  it('setColumns with no target on a document with several sections changes nothing and lists them', async () => {
    const s = await open('three-sections');
    const before = sectPrs(s).map(colsOf);
    const bad = await run(s, { action: 'section', operation: 'setColumns', columns: 2 });
    expect(bad.success).toBe(false);
    const text = JSON.stringify(bad.errors);
    expect(text).toContain('3 sections');
    expect(text).toContain('One A');
    expect(sectPrs(s).map(colsOf)).toEqual(before);
  });

  it('setColumns with no target on a one-section document applies', async () => {
    const s = await open('single');
    await ok(s, { action: 'section', operation: 'setColumns', columns: 2 });
    expect(sectPrs(s).map(colsOf)).toEqual(['2']);
  });

  it('pageBorder takes a paragraph id for one section, and with no target borders every section', async () => {
    const one = await open('three-sections');
    await ok(one, { action: 'pageBorder', target: idOf(one, 2), style: 'single' });
    expect(sectPrs(one).map(bordered)).toEqual([false, false, true]);
    const all = await open('three-sections');
    await ok(all, { action: 'pageBorder', style: 'single' });
    expect(sectPrs(all).map(bordered)).toEqual([true, true, true]);
  });

  it('pageSetup takes a paragraph id for one section, and with no target changes every section', async () => {
    const one = await open('three-sections');
    const before = sectPrs(one).map(topMargin);
    await ok(one, { action: 'pageSetup', target: idOf(one, 1), margins: { top: '2in' } });
    const after = sectPrs(one).map(topMargin);
    expect(after[0]).toBe(before[0]);
    expect(after[1]).toBe('2880');
    expect(after[2]).toBe(before[2]);
    const all = await open('three-sections');
    await ok(all, { action: 'pageSetup', margins: { top: '2in' } });
    expect(sectPrs(all).map(topMargin)).toEqual(['2880', '2880', '2880']);
  });

  it('the id of a table names its section', async () => {
    const s = await open('table-before-break');
    const table = s.ast.sections.flatMap((x, i) => x.nodes.map((n) => ({ n, i }))).find(({ n }) => n.type === 'table')!;
    await ok(s, { action: 'section', operation: 'setColumns', target: table.n.id, columns: 2 });
    const cols = sectPrs(s).map(colsOf);
    expect(cols[table.i]).toBe('2');
    expect(cols.filter((c) => c === '2')).toHaveLength(1);
  });
});
