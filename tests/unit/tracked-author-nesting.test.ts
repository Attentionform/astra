/**
 * Row 72: your own pending changes and another author's behave as in Word (checked with Word on 2026-12-09):
 * deleting your own insertion removes it without a trace; deleting another author's insertion nests a deletion
 * inside it; text typed into another author's insertion is an insertion of its own beside it.
 */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, createBlankDocxBuffer } from '@attentionform/astra-engine';

const P = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;

async function session() {
  const zip = new AdmZip(createBlankDocxBuffer('blank'));
  zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace(/<w:body>[\s\S]*?(<w:sectPr)/, `<w:body>${P('First')}${P('Last')}$1`)));
  zip.updateFile('word/settings.xml', Buffer.from(zip.readAsText('word/settings.xml').replace(/(<w:zoom[^>]*\/>)/, '$1<w:trackRevisions/>')));
  const parser = new DocxParser(zip.toBuffer());
  const ast: any = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const run = async (operation: Record<string, unknown>) => {
    const result: any = await engine.executeBatch({ operations: [operation] } as never);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    return result;
  };
  await run({ action: 'insert', type: 'paragraph', anchor: ast.sections[0].nodes[0].id, position: 'after', text: 'Mine and more', author: 'Alice' });
  const mineId = (): string => ast.sections.flatMap((s: any) => s.nodes).find((n: any) => /Mine/.test(n.metadata?.text ?? ''))?.id;
  const body = (): string => {
    const xml = new AdmZip(parser.rezip()).readAsText('word/document.xml');
    return xml.slice(xml.indexOf('<w:body>'), xml.indexOf('<w:sectPr'));
  };
  const resolved = async (operation: 'acceptAll' | 'rejectAll') => {
    const p2 = new DocxParser(parser.rezip());
    const a2: any = await p2.getAST();
    const result: any = await new OperationEngine(a2, p2).executeBatch({ operations: [{ action: 'trackedChange', operation }] } as never);
    expect(result.revisionResolution?.unresolved ?? []).toEqual([]);
    const xml = new AdmZip(p2.rezip()).readAsText('word/document.xml');
    return (xml.slice(xml.indexOf('<w:body>'), xml.indexOf('<w:sectPr')).match(/<w:t[ >][^<]*|<w:t>[^<]*/g) ?? []).map((t) => t.replace(/<w:t[^>]*>/, ''));
  };
  return { run, mineId, body, resolved, ast, parser };
}

describe('own and other authors in tracked edits', () => {
  it('deleting your own inserted paragraph removes it without a trace', async () => {
    const s = await session();
    const before = s.body();
    expect(before).toContain('w:author="Alice"');
    await s.run({ action: 'delete', target: s.mineId(), author: 'Alice' });
    const xml = s.body();
    expect(xml).not.toContain('Mine');
    expect(xml).not.toMatch(/<w:(ins|del) /);
    expect(s.mineId()).toBeUndefined();
  });

  it("deleting another author's inserted paragraph nests the deletion inside the insertion", async () => {
    const s = await session();
    await s.run({ action: 'delete', target: s.mineId(), author: 'Bob' });
    const xml = s.body();
    expect(xml).toMatch(/<w:ins [^>]*w:author="Alice"[^>]*><w:del [^>]*w:author="Bob"/);
    expect(xml).toMatch(/<w:rPr><w:del [^>]*w:author="Bob"[^>]*\/><w:ins [^>]*w:author="Alice"|<w:rPr><w:ins [^>]*w:author="Alice"[^>]*\/><w:del [^>]*w:author="Bob"/);
    expect(await s.resolved('rejectAll')).toEqual(['First', 'Last']);
    expect(await s.resolved('acceptAll')).toEqual(['First', 'Last']);
  });

  it('replacing text inside your own insertion leaves one insertion with the new text', async () => {
    const s = await session();
    await s.run({ action: 'replace', target: s.mineId(), text: 'Mine XYZ more', author: 'Alice' });
    const xml = s.body();
    expect(xml).not.toContain('<w:del ');
    expect(xml).not.toMatch(/<w:ins [^>/]*>(?:(?!<\/w:ins>)[\s\S])*<w:ins /);
    expect(xml).toContain('Mine ');
    expect((await s.resolved('acceptAll')).join('|').replace('Mine |XYZ| more', 'Mine XYZ more')).toBe('First|Mine XYZ more|Last');
    expect(await s.resolved('rejectAll')).toEqual(['First', 'Last']);
  });

  it("replacing text inside another author's insertion makes an insertion beside it, not inside it", async () => {
    const s = await session();
    await s.run({ action: 'replace', target: s.mineId(), text: 'Mine XYZ more', author: 'Bob' });
    const xml = s.body();
    expect(xml).not.toMatch(/<w:ins [^>/]*>(?:(?!<\/w:ins>)[\s\S])*<w:ins /);
    expect(xml).toMatch(/<w:del [^>]*w:author="Bob"/);
    expect(xml).toMatch(/<w:ins [^>]*w:author="Bob"[^>]*><w:r><w:t>XYZ/);
    expect((await s.resolved('acceptAll')).join('')).toBe('FirstMine XYZ moreLast');
    expect(await s.resolved('rejectAll')).toEqual(['First', 'Last']);
  });
});
