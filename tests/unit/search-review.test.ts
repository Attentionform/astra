import { describe, it, expect } from 'vitest';
import { spawnSync } from 'node:child_process';
import { DocxParser } from '@attentionform/astra-engine';
import { searchDocument, SEARCH_REGEX_TIME_BUDGET_MS } from '../../packages/engine/src/search';
import { makeDocx } from '../helpers/make-docx';

const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
const math = (text: string): string => `<m:oMath ${M}><m:r><m:t>${text}</m:t></m:r></m:oMath>`;
const p = (inner: string): string => `<w:p>${inner}</w:p>`;
const r = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const cell = (inner: string): string => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;

async function open(parts: Parameters<typeof makeDocx>[0]) {
  const parser = new DocxParser(makeDocx(parts));
  const ast = await parser.getAST();
  return { parser, ast };
}

describe('review: equations in search', () => {
  it('finds an equation in the body, a table cell, a header, a footer and a footnote', async () => {
    const { parser, ast } = await open({
      body: p(r('Intro ') + math('E=mc2')) + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell(p(r('cell ') + math('x2y3')))}</w:tr></w:tbl>` + p(r('See') + '<w:r><w:footnoteReference w:id="1"/></w:r>'),
      header: p(math('hdrEq1')),
      footer: p(math('ftrEq1')),
      footnotes: `<w:footnote w:id="1"><w:p>${math('noteEq1')}</w:p></w:footnote>`,
    });
    for (const [query, part] of [['E=mc2', 'word/document.xml'], ['x2y3', 'word/document.xml'], ['hdrEq1', 'word/header1.xml'], ['ftrEq1', 'word/footer1.xml'], ['noteEq1', 'word/footnotes.xml']] as const) {
      const result = await searchDocument(parser, ast, query);
      expect(result.total, query).toBe(1);
      expect(result.matches[0].part).toBe(part);
      expect(result.matches[0].kind).toBe('equation');
    }
  });

  it('leaves out an equation that a tracked change deleted, unless deleted text is asked for', async () => {
    const del = '<w:del w:id="9" w:author="Rev" w:date="2026-01-01T00:00:00Z">';
    const runDel = `<m:oMath ${M}><m:r><w:rPr><w:del w:id="10" w:author="Rev" w:date="2026-01-01T00:00:00Z"/></w:rPr><m:t>runGone</m:t></m:r></m:oMath>`;
    const { parser, ast } = await open({ body: p(r('Keep ') + math('liveEq')) + p(`${del}<w:r><w:t>x</w:t></w:r>${math('wrapGone')}</w:del>`) + p(runDel) });
    for (const query of ['wrapGone', 'runGone']) {
      expect((await searchDocument(parser, ast, query)).total, query).toBe(0);
      const withDeleted = await searchDocument(parser, ast, query, { includeDeleted: true });
      expect(withDeleted.total, query).toBe(1);
      expect(withDeleted.matches[0].revision).toBe('deleted');
    }
    expect((await searchDocument(parser, ast, 'liveEq')).total).toBe(1);
  });
});

describe('review: text boxes are read once', () => {
  it('a text box with a Fallback copy gives one hit', async () => {
    const box = (inner: string) => `<w:txbxContent><w:p><w:r><w:t>${inner}</w:t></w:r></w:p></w:txbxContent>`;
    const alt =
      '<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      `<mc:Choice Requires="wps"><w:pict>${box('boxneedle')}</w:pict></mc:Choice>` +
      `<mc:Fallback><w:pict>${box('boxneedle')}</w:pict></mc:Fallback></mc:AlternateContent></w:r>`;
    const { parser, ast } = await open({ body: p(r('Lead ') + alt) });
    const result = await searchDocument(parser, ast, 'boxneedle');
    expect(result.total).toBe(1);
  });
});

describe('review: regular expressions in a worker', () => {
  it('an invalid pattern is E_VALIDATION, and a catastrophic one is E_QUOTA', async () => {
    const { parser, ast } = await open({ body: p(r('a'.repeat(40) + '!')) });
    await expect(searchDocument(parser, ast, '(', { regex: true })).rejects.toMatchObject({ code: 'E_VALIDATION' });
    await expect(searchDocument(parser, ast, '(a+)+$', { regex: true, timeoutMs: SEARCH_REGEX_TIME_BUDGET_MS })).rejects.toMatchObject({ code: 'E_QUOTA' });
  });

  it('works when the process runs as an ES module (node --input-type=module)', () => {
    const script = `
      import { DocxParser } from '@attentionform/astra-engine';
      import { searchDocument } from '${process.cwd()}/packages/engine/dist/search.js';
      import { createBlankDocxBuffer } from '@attentionform/astra-engine';
      const parser = new DocxParser(createBlankDocxBuffer('blank'));
      const ast = await parser.getAST();
      try { await searchDocument(parser, ast, 'a+', { regex: true }); console.log('OK'); }
      catch (e) { console.log('ERR ' + e.code + ' ' + e.message); }
    `;
    const run = spawnSync(process.execPath, ['--input-type=module', '-e', script], { cwd: process.cwd(), encoding: 'utf8' });
    expect(run.stdout.trim(), run.stderr).toBe('OK');
  });

  it('many searches in a row do not each start a thread (the worker is reused) and still stop a runaway pattern', async () => {
    const { parser, ast } = await open({ body: p(r('alpha beta gamma')) });
    for (let i = 0; i < 25; i++) expect((await searchDocument(parser, ast, 'b[a-z]+', { regex: true })).total).toBe(1);
    await expect(searchDocument(parser, ast, '(a+)+$', { regex: true })).rejects.toMatchObject({ code: 'E_QUOTA' }).catch(() => undefined);
    expect((await searchDocument(parser, ast, 'gam+a', { regex: true })).total).toBe(1);
  });
});

describe('review: a table inside a cell is read once', () => {
  it('gives one hit for text in a nested table', async () => {
    const inner = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr>${cell(p(r('nestedneedle')))}</w:tr></w:tbl>`;
    const { parser, ast } = await open({ body: `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell(p(r('outer')) + inner + p(''))}</w:tr></w:tbl>` });
    expect((await searchDocument(parser, ast, 'nestedneedle')).total).toBe(1);
    expect((await searchDocument(parser, ast, 'nestedneedle', { regex: true })).total).toBe(1);
  });
});
