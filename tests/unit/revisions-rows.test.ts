/**
 * A tracked row (Word's row mark and every revision inside it) is resolved as one unit, a table whose rows all go is
 * removed, and what Word leaves behind is left behind. Word's own files are checked in revisions-table-oracle.test.ts;
 * these are the shapes it does not cover.
 */
import { describe, expect, it } from 'vitest';
import { DocxParser, OperationEngine, createBlankDocxBuffer, validateDocxBuffer } from '@attentionform/astra-engine';
import AdmZip from 'adm-zip';

const stamp = (author: string, id: number) => `w:id="${id}" w:author="${author}" w:date="2026-01-01T00:00:00Z"`;

function build(body: string): Buffer {
  const zip = new AdmZip(createBlankDocxBuffer('blank'));
  zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace(/<w:body>[\s\S]*?(<w:sectPr)/, `<w:body>${body}$1`)));
  return zip.toBuffer();
}

async function run(body: string, operations: unknown[]) {
  const parser = new DocxParser(build(body));
  const ast = await parser.getAST();
  const result = await new OperationEngine(ast, parser).executeBatch({ operations } as never);
  return { parser, result, xml: parser.readDocumentXml() };
}

const cell = (text: string, extra = '') => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${extra}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
/** A row Word inserted with Track Changes: the row mark, the paragraph mark and the text are insertions. */
const insertedRow = (text: string, id: number, author = 'A', extra = '') =>
  `<w:tr><w:trPr><w:ins ${stamp(author, id)}/></w:trPr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${extra}</w:tcPr><w:p><w:pPr><w:rPr><w:ins ${stamp(author, id + 1)}/></w:rPr></w:pPr><w:ins ${stamp(author, id + 2)}><w:r><w:t>${text}</w:t></w:r></w:ins></w:p></w:tc></w:tr>`;
const deletedRow = (text: string, id: number, author = 'A') =>
  `<w:tr><w:trPr><w:del ${stamp(author, id)}/></w:trPr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:rPr><w:del ${stamp(author, id + 1)}/></w:rPr></w:pPr><w:del ${stamp(author, id + 2)}><w:r><w:delText>${text}</w:delText></w:r></w:del></w:p></w:tc></w:tr>`;
const plainRow = (text: string, extra = '') => `<w:tr>${cell(text, extra)}</w:tr>`;
const table = (...rows: string[]) => `<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${rows.join('')}</w:tbl><w:p><w:r><w:t>after</w:t></w:r></w:p>`;
const texts = (xml: string) => (xml.match(/<w:(?:t|delText)(?: [^>]*)?>[^<]*/g) ?? []).map((t) => t.replace(/<[^>]*>/, ''));

describe('a tracked row', () => {
  it('reject removes an inserted row, and Accept keeps it', async () => {
    const body = table(plainRow('keep'), insertedRow('new', 10));
    const rejected = await run(body, [{ action: 'trackedChange', operation: 'rejectAll' }]);
    expect(rejected.result.success).toBe(true);
    expect(texts(rejected.xml)).toEqual(['keep', 'after']);
    expect(rejected.xml).not.toMatch(/<w:ins /);
    const accepted = await run(body, [{ action: 'trackedChange', operation: 'acceptAll' }]);
    expect(texts(accepted.xml)).toEqual(['keep', 'new', 'after']);
    expect((await validateDocxBuffer(accepted.parser.rezip())).errors).toEqual([]);
  });

  it('a deletion by another author inside an inserted row goes with the row', async () => {
    const inner = `<w:p><w:pPr><w:rPr><w:ins ${stamp('A', 21)}/></w:rPr></w:pPr><w:ins ${stamp('A', 22)}><w:del ${stamp('B', 23)}><w:r><w:delText>gone</w:delText></w:r></w:del></w:ins></w:p>`;
    const row = `<w:tr><w:trPr><w:ins ${stamp('A', 20)}/></w:trPr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inner}</w:tc></w:tr>`;
    const out = await run(table(plainRow('keep'), row), [{ action: 'trackedChange', operation: 'rejectAll' }]);
    expect(out.result.success).toBe(true);
    expect(out.result.revisionResolution?.unresolved ?? []).toEqual([]);
    expect(texts(out.xml)).toEqual(['keep', 'after']);
  });

  it('selecting the row mark by id resolves the whole row and lists every id', async () => {
    // The next row is another author's: rows that follow each other by one author are one change, as in Word.
    const body = table(plainRow('keep'), insertedRow('new', 10), insertedRow('other', 30, 'B'));
    const out = await run(body, [{ action: 'trackedChange', operation: 'reject', ids: [10] }]);
    expect(out.result.success, JSON.stringify(out.result.errors)).toBe(true);
    expect(texts(out.xml)).toEqual(['keep', 'other', 'after']);
    expect(out.result.revisionResolution?.resolvedIds?.sort()).toEqual([10, 11, 12]);
  });

  it('a table whose every row is deleted is removed, and the text after it stays', async () => {
    const out = await run(table(deletedRow('a', 10), deletedRow('b', 20)), [{ action: 'trackedChange', operation: 'acceptAll' }]);
    expect(out.result.success).toBe(true);
    expect(out.xml).not.toContain('<w:tbl>');
    expect(texts(out.xml)).toEqual(['after']);
  });

  it('a table that is the only content of a cell leaves the cell with a paragraph', async () => {
    const nested = `<w:tbl><w:tblPr><w:tblW w:w="1000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>${deletedRow('inner', 40)}</w:tbl>`;
    const outer = `<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${nested}</w:tc></w:tr></w:tbl><w:p/>`;
    const out = await run(outer, [{ action: 'trackedChange', operation: 'acceptAll' }]);
    expect(out.result.success, JSON.stringify(out.result.errors)).toBe(true);
    expect(out.xml).toMatch(/<w:tc>[\s\S]*<w:p[ >/][\s\S]*<\/w:tc>/);
    expect((await validateDocxBuffer(out.parser.rezip())).errors).toEqual([]);
  });

  it('a row inside a content control is removed with the control', async () => {
    const wrapped = `<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>${insertedRow('new', 50)}</w:sdtContent></w:sdt>`;
    const out = await run(table(plainRow('keep'), wrapped), [{ action: 'trackedChange', operation: 'rejectAll' }]);
    expect(out.result.success).toBe(true);
    expect(out.xml).not.toContain('<w:sdt>');
    expect(texts(out.xml)).toEqual(['keep', 'after']);
  });

  it('a deleted row that started a vertical merge hands the start to the next row', async () => {
    const start = `<w:tr><w:trPr><w:del ${stamp('A', 60)}/></w:trPr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vMerge w:val="restart"/></w:tcPr><w:p><w:pPr><w:rPr><w:del ${stamp('A', 61)}/></w:rPr></w:pPr><w:del ${stamp('A', 62)}><w:r><w:delText>m</w:delText></w:r></w:del></w:p></w:tc></w:tr>`;
    const out = await run(table(start, plainRow('x', '<w:vMerge/>'), plainRow('y', '<w:vMerge/>')), [{ action: 'trackedChange', operation: 'acceptAll' }]);
    expect(out.result.success).toBe(true);
    expect(out.xml.match(/<w:vMerge w:val="restart"\/>/g)).toHaveLength(1);
    expect(out.xml.match(/<w:vMerge\/>/g)).toHaveLength(1);
  });

  it('a row that holds a comment anchored outside it is kept and reported', async () => {
    const row = `<w:tr><w:trPr><w:ins ${stamp('A', 70)}/></w:trPr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:rPr><w:ins ${stamp('A', 71)}/></w:rPr></w:pPr><w:commentRangeStart w:id="5"/><w:ins ${stamp('A', 72)}><w:r><w:t>c</w:t></w:r></w:ins></w:p></w:tc></w:tr>`;
    const body = `<w:p><w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r></w:p>${table(plainRow('keep'), row)}`;
    const out = await run(body, [{ action: 'trackedChange', operation: 'rejectAll' }]);
    expect(texts(out.xml)).toContain('c');
    expect(out.result.revisionResolution?.unresolved?.length).toBeGreaterThan(0);
    expect(JSON.stringify(out.result.revisionResolution?.unresolved)).toContain('comment');
  });
});


// Cells of a column that Word (or ASTra) inserted or deleted with Track Changes, and a vertical merge.
const marked = (text: string, mark: string, extra = '') =>
  `<w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/>${extra}${mark}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const plain = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const insertedCell = (text: string, id: number) => marked(text, `<w:cellIns ${stamp('A', id)}/>`);
const deletedCell = (text: string, id: number) => marked(text, `<w:cellDel ${stamp('A', id)}/>`);
const grid = (n: number) => `<w:tblGrid>${'<w:gridCol w:w="1000"/>'.repeat(n)}</w:tblGrid>`;
const wide = (n: number, ...rows: string[][]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="${n * 1000}" w:type="dxa"/></w:tblPr>${grid(n)}${rows.map((r) => `<w:tr>${r.join('')}</w:tr>`).join('')}</w:tbl><w:p/>`;
const columns = (xml: string) => (xml.match(/<w:gridCol /g) ?? []).length;

describe('tracked cells', () => {
  it('reject removes an inserted column from every row and from the grid; accept keeps it', async () => {
    const body = wide(3, [plain('a1'), insertedCell('new1', 10), plain('c1')], [plain('a2'), insertedCell('new2', 20), plain('c2')]);
    const rejected = await run(body, [{ action: 'trackedChange', operation: 'rejectAll' }]);
    expect(rejected.result.success).toBe(true);
    expect(texts(rejected.xml)).toEqual(['a1', 'c1', 'a2', 'c2']);
    expect(columns(rejected.xml)).toBe(2);
    expect(rejected.result.revisionResolution?.unresolved ?? []).toEqual([]);
    const accepted = await run(body, [{ action: 'trackedChange', operation: 'acceptAll' }]);
    expect(texts(accepted.xml)).toEqual(['a1', 'new1', 'c1', 'a2', 'new2', 'c2']);
    expect(columns(accepted.xml)).toBe(3);
    expect(accepted.xml).not.toContain('cellIns');
  });

  it('choosing one cell mark resolves the whole column change; the other pending column change stays', async () => {
    const body = wide(4, [plain('a1'), insertedCell('x1', 10), insertedCell('y1', 30), plain('d1')], [plain('a2'), insertedCell('x2', 20), insertedCell('y2', 40), plain('d2')]);
    const out = await run(body, [{ action: 'trackedChange', operation: 'reject', ids: [10] }]);
    expect(out.result.success, JSON.stringify(out.result.errors)).toBe(true);
    expect([...(out.result.revisionResolution?.resolvedIds ?? [])].sort()).toEqual([10, 20]);
    expect(texts(out.xml)).toEqual(['a1', 'y1', 'd1', 'a2', 'y2', 'd2']);
    expect(columns(out.xml)).toBe(3);
    expect(out.xml.match(/<w:cellIns /g)).toHaveLength(2);
    expect((await validateDocxBuffer(out.parser.rezip())).errors).toEqual([]);
  });

  it('accept removes a deleted column from every row and from the grid; reject keeps it', async () => {
    const body = wide(3, [plain('a1'), deletedCell('gone1', 10), plain('c1')], [plain('a2'), deletedCell('gone2', 20), plain('c2')]);
    const accepted = await run(body, [{ action: 'trackedChange', operation: 'acceptAll' }]);
    expect(accepted.result.success).toBe(true);
    expect(texts(accepted.xml)).toEqual(['a1', 'c1', 'a2', 'c2']);
    expect(columns(accepted.xml)).toBe(2);
    const rejected = await run(body, [{ action: 'trackedChange', operation: 'rejectAll' }]);
    expect(texts(rejected.xml)).toEqual(['a1', 'gone1', 'c1', 'a2', 'gone2', 'c2']);
    expect(columns(rejected.xml)).toBe(3);
    expect(rejected.xml).not.toContain('cellDel');
  });

  it('a cell that is the only one in its row takes the row with it', async () => {
    const body = wide(1, [deletedCell('only', 10)], [plain('stays')]);
    const out = await run(body, [{ action: 'trackedChange', operation: 'acceptAll' }]);
    expect(out.result.success).toBe(true);
    expect(texts(out.xml)).toEqual(['stays']);
  });

  it('reject of a vertical merge goes back to the state before it (vMergeOrig), accept keeps the merge', async () => {
    const start = marked('top', `<w:cellMerge ${stamp('A', 10)} w:vMerge="rest"/>`, '<w:vMerge w:val="restart"/>');
    const below = marked('', `<w:cellMerge ${stamp('A', 11)} w:vMerge="cont"/>`, '<w:vMerge/>');
    const body = wide(1, [start], [below]);
    const rejected = await run(body, [{ action: 'trackedChange', operation: 'rejectAll' }]);
    expect(rejected.result.success).toBe(true);
    expect(rejected.xml).not.toContain('w:vMerge');
    const accepted = await run(body, [{ action: 'trackedChange', operation: 'acceptAll' }]);
    expect(accepted.xml).toContain('<w:vMerge w:val="restart"/>');
    expect(accepted.xml).not.toContain('cellMerge');
  });

  it('reject of an unmerge restores the merge the cell had (vMergeOrig = cont)', async () => {
    const was = marked('', `<w:cellMerge ${stamp('A', 10)} w:vMergeOrig="cont"/>`);
    const body = wide(1, [marked('top', '', '<w:vMerge w:val="restart"/>')], [was]);
    const out = await run(body, [{ action: 'trackedChange', operation: 'rejectAll' }]);
    expect(out.result.success).toBe(true);
    expect(out.xml.match(/<w:vMerge\/>/g)).toHaveLength(1);
  });
});
