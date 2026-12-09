import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, validateDocxBuffer } from '@attentionform/astra-engine';
import { makeDocx } from '../helpers/make-docx';

const para = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const page = '<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:t xml:space="preserve"> of Acme report</w:t></w:r></w:p>';

async function open(parts: Parameters<typeof makeDocx>[0]) {
  const parser = new DocxParser(makeDocx(parts));
  const ast = await parser.getAST();
  return { parser, ast, engine: new OperationEngine(ast, parser) };
}
type T = Awaited<ReturnType<typeof open>>;
const idsOf = (t: T, part: string) => t.parser.getHeaderFooterParagraphIds().find((p) => p.part === part)!.ids;
const partXml = (t: T, part: string) => new AdmZip(t.parser.rezip()).readAsText(part);
const run = (t: T, op: Record<string, unknown>) => t.engine.executeBatch({ operations: [op] } as never);

describe('paragraph operations work on header and footer paragraphs', () => {
  it('replace with find changes text in a footer and keeps the page number field', async () => {
    const t = await open({ body: para('Body'), footer: page });
    const [id] = idsOf(t, 'word/footer1.xml');
    const r = await run(t, { action: 'replace', target: id, find: 'Acme', text: 'Globex' });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    const xml = partXml(t, 'word/footer1.xml');
    expect(xml).toContain('Globex');
    expect(xml).toMatch(/fldSimple[^>]*PAGE/);
    expect(xml).not.toContain('Acme');
    expect(r.warnings.join(' ')).toMatch(/Replaced 1 occurrence/);
    const verdict = await validateDocxBuffer(t.parser.rezip());
    expect(verdict.ok, JSON.stringify(verdict.errors)).toBe(true);
  });

  it('replace sets the whole text of a header paragraph and the id stays', async () => {
    const t = await open({ body: para('Body'), header: para('Old title') + para('Second') });
    const ids = idsOf(t, 'word/header1.xml');
    const r = await run(t, { action: 'replace', target: ids[0], text: 'New title' });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    expect(partXml(t, 'word/header1.xml')).toContain('New title');
    expect(idsOf(t, 'word/header1.xml')).toEqual(ids);
  });

  it('a tracked replace in a header records the change', async () => {
    const t = await open({ body: para('Body'), header: para('Draft title') });
    const [id] = idsOf(t, 'word/header1.xml');
    const r = await run(t, { action: 'replace', target: id, find: 'Draft', text: 'Final', trackChanges: true, author: 'Rev' });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    const xml = partXml(t, 'word/header1.xml');
    expect(xml).toMatch(/<w:ins /);
    expect(xml).toMatch(/<w:delText[^>]*>Draft/);
  });

  it('style formats a header paragraph', async () => {
    const t = await open({ body: para('Body'), header: para('Title') });
    const [id] = idsOf(t, 'word/header1.xml');
    const r = await run(t, { action: 'style', target: id, bold: true, alignment: 'center' });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    const xml = partXml(t, 'word/header1.xml');
    expect(xml).toContain('<w:b/>');
    expect(xml).toMatch(/<w:jc w:val="center"\/>/);
  });

  it('insert adds a paragraph after a header paragraph and names its id; the others keep theirs', async () => {
    const t = await open({ body: para('Body'), header: para('One') + para('Two') });
    const before = idsOf(t, 'word/header1.xml');
    const r = await run(t, { action: 'insert', type: 'paragraph', anchor: before[0], position: 'after', text: 'Between' });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    const xml = partXml(t, 'word/header1.xml');
    expect(xml.indexOf('One')).toBeLessThan(xml.indexOf('Between'));
    expect(xml.indexOf('Between')).toBeLessThan(xml.indexOf('Two'));
    const after = idsOf(t, 'word/header1.xml');
    expect(after).toHaveLength(3);
    expect(after[0]).toBe(before[0]);
    expect(after[2]).toBe(before[1]);
    expect(r.warnings.join(' ')).toContain(after[1]);
  });

  it('delete removes a header paragraph', async () => {
    const t = await open({ body: para('Body'), header: para('One') + para('Two') });
    const ids = idsOf(t, 'word/header1.xml');
    const r = await run(t, { action: 'delete', target: ids[1] });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    expect(partXml(t, 'word/header1.xml')).not.toContain('Two');
    expect(idsOf(t, 'word/header1.xml')).toEqual([ids[0]]);
  });

  it('works on the first-page and even-page variants', async () => {
    const t = await open({ body: para('Body') });
    for (const pageType of ['first', 'even'] as const) {
      const set = await run(t, { action: 'headerFooter', operation: 'set', targetType: 'header', pageType, text: `${pageType} header` });
      expect(set.success, JSON.stringify(set.errors)).toBe(true);
    }
    const parts = t.parser.getHeaderFooterParagraphIds().filter((p) => p.part.includes('header'));
    expect(parts.length).toBe(2);
    for (const part of parts) {
      const r = await run(t, { action: 'replace', target: part.ids[0], find: 'header', text: 'HEAD' });
      expect(r.success, JSON.stringify(r.errors)).toBe(true);
      expect(partXml(t, part.part)).toContain('HEAD');
    }
  });

  it('says which sections share the header', async () => {
    const shared = '<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rId_header1"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr><w:r><w:t>End of one</w:t></w:r></w:p>';
    const t = await open({ body: shared + para('Two'), header: para('Shared title') });
    const [id] = idsOf(t, 'word/header1.xml');
    const r = await run(t, { action: 'replace', target: id, find: 'Shared', text: 'Common' });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    expect(r.warnings.join(' ')).toMatch(/shared by sections 1, 2|sections 1 and 2/);
  });

  it('an unknown id still fails as before', async () => {
    const t = await open({ body: para('Body'), header: para('One') });
    const r = await run(t, { action: 'replace', target: 'ZZZZZZZZ', find: 'One', text: 'x' });
    expect(r.success).toBe(false);
    expect(r.errors[0].error).toMatch(/not found/);
  });

  it('a failed batch puts the header back as it was', async () => {
    const t = await open({ body: para('Body'), header: para('Keep this') });
    const [id] = idsOf(t, 'word/header1.xml');
    const before = partXml(t, 'word/header1.xml');
    const r = await t.engine.executeBatch({
      rollbackOnError: true,
      operations: [
        { action: 'replace', target: id, find: 'Keep', text: 'Lose' },
        { action: 'replace', target: 'ZZZZZZZZ', text: 'x' },
      ],
    } as never);
    expect(r.success).toBe(false);
    expect(partXml(t, 'word/header1.xml')).toBe(before);
  });

  it('survives a save and a reopen with the same ids', async () => {
    const t = await open({ body: para('Body'), footer: page });
    const [id] = idsOf(t, 'word/footer1.xml');
    await run(t, { action: 'replace', target: id, find: 'Acme', text: 'Globex' });
    const reopened = new DocxParser(Buffer.from(t.parser.rezip()));
    await reopened.getAST();
    expect(reopened.getHeaderFooterParagraphIds().find((p) => p.part === 'word/footer1.xml')!.ids).toEqual([id]);
    expect(new AdmZip(Buffer.from(reopened.rezip())).readAsText('word/footer1.xml')).toContain('Globex');
  });
});

describe('review: tracked formatting and fields, and tables, in headers and footers', () => {
  const cellTable = (text: string) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para(text)}</w:tc><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para('Right')}</w:tc></w:tr></w:tbl>${para('After table')}`;

  it('a tracked style on a header paragraph records the old formatting and says what it ignored', async () => {
    const t = await open({ body: para('Body'), header: para('Title') });
    const [id] = idsOf(t, 'word/header1.xml');
    const r = await run(t, { action: 'style', target: id, bold: true, trackChanges: true, author: 'Rev', params: { bogusKey: 1 } });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    expect(partXml(t, 'word/header1.xml')).toMatch(/<w:rPrChange /);
    expect(r.revisionIds?.length ?? 0).toBeGreaterThan(0);
    expect(r.notTracked ?? []).toEqual([]);
    expect(r.warnings.join(' ')).toMatch(/bogusKey/);
    expect((await validateDocxBuffer(t.parser.rezip())).ok).toBe(true);
  });

  it('a style on a header paragraph with document tracking on is recorded too', async () => {
    const t = await open({ body: para('Body'), header: para('Title') });
    t.ast.settings.trackChanges = true;
    const [id] = idsOf(t, 'word/header1.xml');
    const r = await run(t, { action: 'style', target: id, alignment: 'center' });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    expect(partXml(t, 'word/header1.xml')).toMatch(/<w:pPrChange /);
  });

  it('a tracked page number in a footer is a tracked insertion', async () => {
    const t = await open({ body: para('Body'), footer: para('Confidential') });
    const r = await run(t, { action: 'field', operation: 'insertPageNumber', target: 'footer', trackChanges: true, author: 'Rev' });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    const xml = partXml(t, 'word/footer1.xml');
    expect(xml).toMatch(/<w:ins /);
    expect(xml).toContain('PAGE');
    expect(r.revisionIds?.length ?? 0).toBeGreaterThan(0);
    expect((await validateDocxBuffer(t.parser.rezip())).ok).toBe(true);
  });

  it('a tracked word count in a header is a tracked insertion', async () => {
    const t = await open({ body: para('Body'), header: para('Title') });
    const r = await run(t, { action: 'field', operation: 'insertWordCount', target: 'header', trackChanges: true });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    expect(partXml(t, 'word/header1.xml')).toMatch(/<w:ins /);
  });

  it('an untracked page number in a footer carries no revision', async () => {
    const t = await open({ body: para('Body'), footer: para('Confidential') });
    const r = await run(t, { action: 'field', operation: 'insertPageNumber', target: 'footer' });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    expect(partXml(t, 'word/footer1.xml')).not.toMatch(/<w:ins /);
  });

  it('deleting the only paragraph of a header table cell does not leave an empty cell', async () => {
    const t = await open({ body: para('Body'), header: cellTable('Left') });
    const ids = idsOf(t, 'word/header1.xml');
    const r = await run(t, { action: 'delete', target: ids[0] });
    const verdict = await validateDocxBuffer(t.parser.rezip());
    // Either the delete is refused with a remedy, or the cell is cleared: the file must be valid either way.
    if (r.success) expect(verdict.ok, JSON.stringify(verdict.errors)).toBe(true);
    else expect(r.errors[0].error).toMatch(/cell/i);
    expect(verdict.ok, JSON.stringify(verdict.errors)).toBe(true);
  });

  it('a paragraph that is not the last one of its header cell can be deleted', async () => {
    const two = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para('One')}${para('Two')}</w:tc></w:tr></w:tbl>${para('After')}`;
    const t = await open({ body: para('Body'), header: two });
    const ids = idsOf(t, 'word/header1.xml');
    const r = await run(t, { action: 'delete', target: ids[0] });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    expect(partXml(t, 'word/header1.xml')).not.toContain('>One<');
    expect((await validateDocxBuffer(t.parser.rezip())).ok).toBe(true);
  });

  it('a paragraph inserted next to a header cell paragraph stays in the cell', async () => {
    const t = await open({ body: para('Body'), header: cellTable('Left') });
    const ids = idsOf(t, 'word/header1.xml');
    const r = await run(t, { action: 'insert', type: 'paragraph', anchor: ids[0], position: 'after', text: 'Inside' });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    expect((await validateDocxBuffer(t.parser.rezip())).ok).toBe(true);
    expect(partXml(t, 'word/header1.xml')).toMatch(/<w:tc>(?:(?!<\/w:tc>).)*Inside/s);
  });
});

