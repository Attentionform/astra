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

describe('tables: own and other authors', () => {
  async function withTable(author: string) {
    const zip = new AdmZip(createBlankDocxBuffer('blank'));
    zip.updateFile('word/settings.xml', Buffer.from(zip.readAsText('word/settings.xml').replace(/(<w:zoom[^>]*\/>)/, '$1<w:trackRevisions/>')));
    const parser = new DocxParser(zip.toBuffer());
    const ast: any = await parser.getAST();
    const engine = new OperationEngine(ast, parser);
    await engine.executeBatch({ operations: [{ action: 'insert', type: 'table', anchor: ast.sections[0].nodes[0].id, position: 'after', headers: ['A', 'B'], rows: [['1', '2']], author } ] } as never);
    const tbl = ast.sections[0].nodes.find((n: any) => n.type === 'table').id;
    return { engine, ast, tbl, xml: () => new AdmZip(parser.rezip()).readAsText('word/document.xml') };
  }

  it('deleting a table you inserted removes it without a trace', async () => {
    const s = await withTable('Alice');
    const out: any = await s.engine.executeBatch({ operations: [{ action: 'delete', target: s.tbl, author: 'Alice' }] } as never);
    expect(out.success, JSON.stringify(out.errors)).toBe(true);
    expect(s.xml()).not.toContain('<w:tbl>');
  });

  it("deleting another author's table marks its rows deleted inside their insertion", async () => {
    const s = await withTable('Alice');
    const out: any = await s.engine.executeBatch({ operations: [{ action: 'delete', target: s.tbl, author: 'Bob' }] } as never);
    expect(out.success, JSON.stringify(out.errors)).toBe(true);
    expect(s.xml()).toMatch(/<w:trPr>(?:(?!<\/w:trPr>)[\s\S])*<w:del [^>]*w:author="Bob"/);
  });

  it('deleting an added row of your own removes it; deleting a row of someone else deletes it in a mark of your own', async () => {
    const s = await withTable('Alice');
    const mine: any = await s.engine.executeBatch({ operations: [{ action: 'table', target: s.tbl, params: { op: 'addRow', afterIndex: 1, cells: ['x', 'y'] }, author: 'Bob' }] } as never);
    expect(mine.success, JSON.stringify(mine.errors)).toBe(true);
    const rowsBefore = (s.xml().match(/<w:tr[ >]/g) ?? []).length;
    const gone: any = await s.engine.executeBatch({ operations: [{ action: 'table', target: s.tbl, params: { op: 'deleteRow', index: 2 }, author: 'Bob' }] } as never);
    expect(gone.success, JSON.stringify(gone.errors)).toBe(true);
    expect((s.xml().match(/<w:tr[ >]/g) ?? []).length).toBe(rowsBefore - 1);
  });
});

describe('columns: pending insertions', () => {
  async function tableWithColumn(author: string) {
    const zip = new AdmZip(createBlankDocxBuffer('blank'));
    zip.updateFile('word/settings.xml', Buffer.from(zip.readAsText('word/settings.xml').replace(/(<w:zoom[^>]*\/>)/, '$1<w:trackRevisions/>')));
    const parser = new DocxParser(zip.toBuffer());
    const ast: any = await parser.getAST();
    const engine = new OperationEngine(ast, parser);
    await engine.executeBatch({ operations: [{ action: 'insert', type: 'table', anchor: ast.sections[0].nodes[0].id, position: 'after', headers: ['A', 'B'], rows: [['1', '2']], trackChanges: false }] } as never);
    const tbl = ast.sections[0].nodes.find((n: any) => n.type === 'table').id;
    const added: any = await engine.executeBatch({ operations: [{ action: 'table', target: tbl, params: { op: 'addColumn' }, author }] } as never);
    expect(added.success, JSON.stringify(added.errors)).toBe(true);
    return { engine, tbl, xml: () => new AdmZip(parser.rezip()).readAsText('word/document.xml') };
  }

  it("deleting another author's pending column removes it without a trace, as Word does", async () => {
    const s = await tableWithColumn('Alice');
    expect(s.xml()).toContain('<w:cellIns');
    const out: any = await s.engine.executeBatch({ operations: [{ action: 'table', target: s.tbl, params: { op: 'deleteColumn', index: 3 }, author: 'Bob' }] } as never);
    expect(out.success, JSON.stringify(out.errors)).toBe(true);
    expect(s.xml()).not.toContain('<w:cellIns');
    expect(s.xml()).not.toContain('<w:cellDel');
    expect((s.xml().match(/<w:tc>/g) ?? []).length).toBe(4);
  });

  it('deleting a column nobody added keeps its cells and marks them deleted', async () => {
    const s = await tableWithColumn('Alice');
    const out: any = await s.engine.executeBatch({ operations: [{ action: 'table', target: s.tbl, params: { op: 'deleteColumn', index: 1 }, author: 'Bob' }] } as never);
    expect(out.success, JSON.stringify(out.errors)).toBe(true);
    expect((s.xml().match(/<w:cellDel/g) ?? []).length).toBe(2);
  });
});

describe('a row replacement resolves as one change when one revision is chosen', () => {
  it('accepting one id of a merge brings in the other rows of the replacement', async () => {
    const zip = new AdmZip(createBlankDocxBuffer('blank'));
    zip.updateFile('word/settings.xml', Buffer.from(zip.readAsText('word/settings.xml').replace(/(<w:zoom[^>]*\/>)/, '$1<w:trackRevisions/>')));
    const parser = new DocxParser(zip.toBuffer());
    const ast: any = await parser.getAST();
    const engine = new OperationEngine(ast, parser);
    await engine.executeBatch({ operations: [{ action: 'insert', type: 'table', anchor: ast.sections[0].nodes[0].id, position: 'after', headers: ['A', 'B'], rows: [['1', '2']], trackChanges: false }] } as never);
    const tbl = ast.sections[0].nodes.find((n: any) => n.type === 'table').id;
    const out: any = await engine.executeBatch({ operations: [{ action: 'table', target: tbl, params: { op: 'mergeCells', fromRow: 2, fromCol: 1, toRow: 2, toCol: 2 } }] } as never);
    expect(out.success, JSON.stringify(out.errors)).toBe(true);
    const xml = new AdmZip(parser.rezip()).readAsText('word/document.xml');
    const rowMark = /<w:trPr>(?:(?!<\/w:trPr>)[\s\S])*?<w:ins [^>]*w:id="(\d+)"/.exec(xml);
    expect(rowMark, xml.slice(xml.indexOf('<w:tbl>'), xml.indexOf('<w:tbl>') + 1500)).not.toBeNull();
    const reparsed = new DocxParser(parser.rezip());
    const a2: any = await reparsed.getAST();
    const res: any = await new OperationEngine(a2, reparsed).executeBatch({ operations: [{ action: 'trackedChange', operation: 'accept', ids: [Number(rowMark![1])] }] } as never);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    const after = new AdmZip(reparsed.rezip()).readAsText('word/document.xml');
    // The old row went with the new one: no deleted row is left over beside the accepted merged row.
    expect(after).not.toMatch(/<w:trPr>(?:(?!<\/w:trPr>)[\s\S])*<w:del /);
    expect((after.match(/<w:tr[ >]/g) ?? []).length).toBe(2);
  });
});

describe("another author's pending row deleted as a whole", () => {
  it('nests the deletion inside the insertion, on the runs and on the paragraph marks', async () => {
    const zip = new AdmZip(createBlankDocxBuffer('blank'));
    zip.updateFile('word/settings.xml', Buffer.from(zip.readAsText('word/settings.xml').replace(/(<w:zoom[^>]*\/>)/, '$1<w:trackRevisions/>')));
    const parser = new DocxParser(zip.toBuffer());
    const ast: any = await parser.getAST();
    const engine = new OperationEngine(ast, parser);
    await engine.executeBatch({ operations: [{ action: 'insert', type: 'table', anchor: ast.sections[0].nodes[0].id, position: 'after', headers: ['A', 'B'], rows: [['1', '2']], trackChanges: false }] } as never);
    const tbl = ast.sections[0].nodes.find((n: any) => n.type === 'table').id;
    await engine.executeBatch({ operations: [{ action: 'table', target: tbl, params: { op: 'addRow', afterIndex: 2, cells: ['x', 'y'] }, author: 'Alice' }] } as never);
    const out: any = await engine.executeBatch({ operations: [{ action: 'table', target: tbl, params: { op: 'deleteRow', index: 3 }, author: 'Bob' }] } as never);
    expect(out.success, JSON.stringify(out.errors)).toBe(true);
    const xml = new AdmZip(parser.rezip()).readAsText('word/document.xml');
    // No deleted text outside a deletion, and each paragraph mark holds both marks.
    expect(xml).not.toMatch(/<w:ins [^>]*>(?:(?!<\/w:ins>)(?!<w:del )[\s\S])*<w:delText/);
    expect(xml).toMatch(/<w:ins [^>]*w:author="Alice"[^>]*><w:del [^>]*w:author="Bob"/);
    expect(xml.match(/<w:rPr>(?:<w:ins [^>]*w:author="Alice"[^>]*\/>|<w:del [^>]*w:author="Bob"[^>]*\/>){2}<\/w:rPr>/)?.[0], xml.slice(xml.indexOf('<w:tbl>'), xml.indexOf('<w:tbl>') + 200)).toBeDefined();
  });
});

describe('choosing a row mark resolves the revisions of the same change inside the row', () => {
  async function twoAuthorTable() {
    const zip = new AdmZip(createBlankDocxBuffer('blank'));
    zip.updateFile('word/settings.xml', Buffer.from(zip.readAsText('word/settings.xml').replace(/(<w:zoom[^>]*\/>)/, '$1<w:trackRevisions/>')));
    const parser = new DocxParser(zip.toBuffer());
    const ast: any = await parser.getAST();
    const engine = new OperationEngine(ast, parser);
    await engine.executeBatch({ operations: [{ action: 'insert', type: 'table', anchor: ast.sections[0].nodes[0].id, position: 'after', headers: ['A', 'B'], rows: [['1', '2']], trackChanges: false }] } as never);
    const tbl = ast.sections[0].nodes.find((n: any) => n.type === 'table').id;
    await engine.executeBatch({ operations: [{ action: 'table', target: tbl, params: { op: 'addRow', afterIndex: 2, cells: ['x', 'y'] }, author: 'Alice' }] } as never);
    await engine.executeBatch({ operations: [{ action: 'table', target: tbl, params: { op: 'deleteRow', index: 3 }, author: 'Bob' }] } as never);
    return parser.rezip();
  }
  const pending = (xml: string, author: string) => (xml.match(new RegExp(`<w:(?:ins|del) [^>]*w:author="${author}"`, 'g')) ?? []).length;

  it("rejecting Bob's row deletion by its row mark leaves no deletion of his behind, and Alice's insertion stays", async () => {
    const bytes = await twoAuthorTable();
    const xml = new AdmZip(bytes).readAsText('word/document.xml');
    const mark = /<w:trPr>(?:(?!<\/w:trPr>)[\s\S])*?<w:del [^>]*w:author="Bob"[^>]*w:id="(\d+)"/.exec(xml);
    expect(mark).not.toBeNull();
    const parser = new DocxParser(bytes);
    const ast: any = await parser.getAST();
    const res: any = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'trackedChange', operation: 'reject', ids: [Number(mark![1])] }] } as never);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    const after = new AdmZip(parser.rezip()).readAsText('word/document.xml');
    expect(pending(after, 'Bob')).toBe(0);
    expect(pending(after, 'Alice')).toBeGreaterThan(0);
    expect(after).not.toContain('<w:delText>x</w:delText>');
  });

  it("accepting Alice's row insertion by its row mark leaves none of her insertions in the row", async () => {
    const bytes = await twoAuthorTable();
    const xml = new AdmZip(bytes).readAsText('word/document.xml');
    const mark = /<w:trPr>(?:(?!<\/w:trPr>)[\s\S])*?<w:ins [^>]*w:author="Alice"[^>]*w:id="(\d+)"/.exec(xml);
    expect(mark).not.toBeNull();
    const parser = new DocxParser(bytes);
    const ast: any = await parser.getAST();
    const res: any = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'trackedChange', operation: 'accept', ids: [Number(mark![1])] }] } as never);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    const after = new AdmZip(parser.rezip()).readAsText('word/document.xml');
    expect(pending(after, 'Alice')).toBe(0);
    expect(pending(after, 'Bob')).toBeGreaterThan(0);
  });
});

describe('several reviewers on one table keep every revision id unique', () => {
  it('a row deleted in the middle of a tracked split, and a column deleted beside a tracked merge, validate', async () => {
    const zip = new AdmZip(createBlankDocxBuffer('blank'));
    zip.updateFile('word/settings.xml', Buffer.from(zip.readAsText('word/settings.xml').replace(/(<w:zoom[^>]*\/>)/, '$1<w:trackRevisions/>')));
    const parser = new DocxParser(zip.toBuffer());
    const ast: any = await parser.getAST();
    const engine = new OperationEngine(ast, parser);
    await engine.executeBatch({ operations: [{ action: 'insert', type: 'table', anchor: ast.sections[0].nodes[0].id, position: 'after', headers: ['P', 'S', 'E', 'O'], rows: [['Design', 'Jan', 'Feb', 'Ana'], ['Build', 'Mar', 'Jun', 'Ben'], ['Test', 'Jul', 'Aug', 'Cleo']], trackChanges: false }] } as never);
    const tbl = ast.sections[0].nodes.find((n: any) => n.type === 'table').id;
    const steps = [
      { params: { op: 'mergeCells', fromRow: 2, fromCol: 2, toRow: 2, toCol: 3 }, author: 'Dana' },
      { params: { op: 'splitCell', rowIndex: 4, colIndex: 4, rows: 2 }, author: 'Dana' },
      { params: { op: 'deleteColumn', index: 4 }, author: 'Eli' },
      { params: { op: 'deleteRow', index: 6 }, author: 'Eli' },
    ];
    for (const step of steps) {
      const out: any = await engine.executeBatch({ operations: [{ action: 'table', target: tbl, ...step }] } as never);
      expect(out.success, JSON.stringify(out.errors)).toBe(true);
    }
    const xml = new AdmZip(parser.rezip()).readAsText('word/document.xml');
    const ids = [...xml.matchAll(/<w:(?:ins|del|cellIns|cellDel|tcPrChange|trPrChange|tblPrChange|tblGridChange|rPrChange|pPrChange)\b[^>]*w:id="(\d+)"/g)].map((m) => m[1]);
    expect(ids.filter((v, i) => ids.indexOf(v) !== i)).toEqual([]);
  });
});
