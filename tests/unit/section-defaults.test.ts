/**
 * Decision 1 (plan section 9): with no target, pageSetup and pageBorder change every section, and a column count is only
 * applied when there is one section; with several, it is refused and the sections are listed, so a one-column cover is
 * not changed silently. `pageSetup` takes `columns` too, so it follows the same rule as `section.setColumns`.
 */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, createBlankDocxBuffer } from '@attentionform/astra-engine';

async function doc(sections: number) {
  const parser = new DocxParser(createBlankDocxBuffer('blank'));
  const ast: any = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const first = ast.sections[0].nodes[0].id as string;
  const ops: unknown[] = [{ action: 'insert', type: 'paragraph', anchor: first, position: 'after', text: 'Cover', id: 'p_cover' }];
  if (sections > 1) ops.push({ action: 'insert', type: 'sectionBreak', anchor: 'p_cover', position: 'after', breakType: 'nextPage' });
  const made = await engine.executeBatch({ operations: ops } as never);
  expect(made.success, JSON.stringify(made.errors)).toBe(true);
  const run = (operations: unknown[]) => engine.executeBatch({ operations } as never);
  const sectPrs = () => [...new AdmZip(parser.rezip(ast)).readAsText('word/document.xml').matchAll(/<w:sectPr[ >][\s\S]*?<\/w:sectPr>/g)].map((m) => m[0]);
  return { run, sectPrs };
}
const cols = (sectPr: string) => /<w:cols [^>]*w:num="(\d+)"/.exec(sectPr)?.[1] ?? '1';

describe('section settings with no target', () => {
  it('pageSetup columns with no target is refused when there are several sections, and lists them', async () => {
    const d = await doc(2);
    expect(d.sectPrs()).toHaveLength(2);
    const before = d.sectPrs();
    const res: any = await d.run([{ action: 'pageSetup', columns: 2 }]);
    expect(res.success).toBe(false);
    expect(JSON.stringify(res.errors)).toMatch(/2 sections and the request names none/);
    expect(JSON.stringify(res.errors)).toMatch(/sectionIndex/);
    expect(d.sectPrs()).toEqual(before);
  });

  it('pageSetup columns with a sectionIndex changes that section only', async () => {
    const d = await doc(2);
    const res: any = await d.run([{ action: 'pageSetup', columns: 2, sectionIndex: 2 }]);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    expect(d.sectPrs().map(cols)).toEqual(['1', '2']);
  });

  it('pageSetup columns with one section needs no target', async () => {
    const d = await doc(1);
    const res: any = await d.run([{ action: 'pageSetup', columns: 2 }]);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    expect(d.sectPrs().map(cols)).toEqual(['2']);
  });

  it('pageSetup margins with no target change every section', async () => {
    const d = await doc(2);
    const res: any = await d.run([{ action: 'pageSetup', margins: { top: "0.5in" } }]);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    for (const s of d.sectPrs()) expect(s).toMatch(/<w:pgMar [^>]*w:top="720"/);
  });

  it('section.setColumns with no target is refused the same way', async () => {
    const d = await doc(2);
    const res: any = await d.run([{ action: 'section', operation: 'setColumns', columns: 2 }]);
    expect(res.success).toBe(false);
    expect(JSON.stringify(res.errors)).toMatch(/2 sections and the request names none/);
  });
});
