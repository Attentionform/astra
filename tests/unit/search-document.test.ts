import { describe, it, expect } from 'vitest';
import { DocxParser } from '@attentionform/astra-engine';
import { searchDocument } from '../../packages/engine/src/search';
import { makeDocx } from '../helpers/make-docx';

const p = (text: string, style?: string): string =>
  `<w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const deleted = (text: string): string =>
  `<w:p><w:del w:id="9" w:author="Eli" w:date="2026-01-01T00:00:00Z"><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del></w:p>`;
const cell = (inner: string): string => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
const STYLES =
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/></w:style>';

async function open(parts: Parameters<typeof makeDocx>[0]) {
  const parser = new DocxParser(makeDocx({ styles: STYLES, ...parts }));
  const ast = await parser.getAST();
  return { parser, ast };
}

describe('searchDocument reads every part of the document with one text', () => {
  const parts = {
    body:
      p('Intro') +
      `<w:p><w:r><w:t>See</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>` +
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
      `<w:tr>${cell(p('Party'))}${cell(p('Name'))}</w:tr><w:tr>${cell(p('Supplier'))}${cell(p('Acme Corp'))}</w:tr></w:tbl>`,
    header: p('Quarterly header Acme'),
    footer: p('Confidential footer Acme'),
    footnotes: '<w:footnote w:id="1"><w:p><w:r><w:t>Footnote about Acme</w:t></w:r></w:p></w:footnote>',
    endnotes: '<w:endnote w:id="1"><w:p><w:r><w:t>Endnote about Acme</w:t></w:r></w:p></w:endnote>',
  };

  it('finds a word in the body, table cells, headers, footers, footnotes and endnotes', async () => {
    const { parser, ast } = await open(parts);
    const result = await searchDocument(parser, ast, 'Acme');
    const where = result.matches.map((h) => h.part).sort();
    expect(where).toEqual(['word/document.xml', 'word/endnotes.xml', 'word/footer1.xml', 'word/footnotes.xml', 'word/header1.xml']);
    expect(result.total).toBe(5);
    const tableHit = result.matches.find((h) => h.part === 'word/document.xml')!;
    expect(tableHit.cell).toMatch(/^t_[0-9A-F]{8}:r2c2$/);
    expect(tableHit.id).toMatch(/^t_/);
  });

  it('plain and regular-expression search give the same hits for the same words', async () => {
    const { parser, ast } = await open(parts);
    const plain = await searchDocument(parser, ast, 'Acme');
    const regex = await searchDocument(parser, ast, 'Acme', { regex: true });
    const key = (r: typeof plain) => r.matches.map((h) => `${h.part}|${h.cell ?? ''}|${h.preview}`);
    expect(key(regex)).toEqual(key(plain));
  });

  it('comments are searched only when asked for', async () => {
    const { parser, ast } = await open({
      body: `<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>Text</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>`,
      comments: '<w:comment w:id="0" w:author="Dana" w:date="2026-01-01T00:00:00Z"><w:p><w:r><w:t>Check the Acme price</w:t></w:r></w:p></w:comment>',
    });
    expect((await searchDocument(parser, ast, 'Acme')).total).toBe(0);
    const all = await searchDocument(parser, ast, 'Acme', { scope: 'all' });
    expect(all.matches.map((h) => h.part)).toEqual(['word/comments.xml']);
  });
});

describe('preview, paging and context', () => {
  it('the preview is centred on the match, and the match offsets point into the preview', async () => {
    const long = `${'lorem ipsum '.repeat(40)}NEEDLE${' dolor sit'.repeat(40)}`;
    const { parser, ast } = await open({ body: p(long) });
    const [hit] = (await searchDocument(parser, ast, 'needle')).matches;
    expect(hit.preview).toContain('NEEDLE');
    expect(hit.preview.length).toBeLessThanOrEqual(240);
    expect(hit.preview.slice(hit.match.start, hit.match.end)).toBe('NEEDLE');
  });

  it('offset and limit reach every hit exactly once and total counts them all', async () => {
    const body = Array.from({ length: 130 }, (_, i) => p(`row ${i} token`)).join('');
    const { parser, ast } = await open({ body });
    const seen: string[] = [];
    let total = 0;
    for (let offset = 0; offset < 130; offset += 50) {
      const page = await searchDocument(parser, ast, 'token', { offset, limit: 50 });
      total = page.total;
      seen.push(...page.matches.map((h) => h.id!));
    }
    expect(total).toBe(130);
    expect(seen).toHaveLength(130);
    expect(new Set(seen).size).toBe(130);
  });

  it('a hit carries the heading path, and a section filter keeps only that section', async () => {
    const { parser, ast } = await open({
      body: p('Terms', 'Heading1') + p('Payment', 'Heading2') + p('pay within 30 days') + p('Delivery', 'Heading2') + p('pay on delivery'),
    });
    const all = await searchDocument(parser, ast, 'pay ');
    expect(all.matches.map((h) => h.headingPath)).toEqual([['Terms', 'Payment'], ['Terms', 'Delivery']]);
    const one = await searchDocument(parser, ast, 'pay ', { section: 'Delivery' });
    expect(one.matches.map((h) => h.preview)).toEqual(['pay on delivery']);
  });
});

describe('text shapes', () => {
  it('matches across runs, a hyperlink, a field result and a content control', async () => {
    const { parser, ast } = await open({
      body:
        `<w:p><w:r><w:t>Hel</w:t></w:r><w:r><w:t>lo wor</w:t></w:r><w:r><w:t>ld</w:t></w:r></w:p>` +
        `<w:p><w:hyperlink w:anchor="x"><w:r><w:t>click </w:t></w:r><w:r><w:t>here</w:t></w:r></w:hyperlink></w:p>` +
        `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Page 7</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>` +
        `<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:r><w:t>inside control</w:t></w:r></w:p></w:sdtContent></w:sdt>`,
    });
    for (const q of ['Hello world', 'click here', 'Page 7', 'inside control']) {
      expect((await searchDocument(parser, ast, q)).total, q).toBe(1);
    }
  });

  it('ignores case for non-ASCII letters, and a pattern that matches nothing but empty text finds nothing', async () => {
    const { parser, ast } = await open({ body: p('Ecole de MÜNCHEN') });
    expect((await searchDocument(parser, ast, 'münchen')).total).toBe(1);
    expect((await searchDocument(parser, ast, 'x*', { regex: true })).total).toBe(0);
    expect((await searchDocument(parser, ast, 'MÜNCHEN', { caseSensitive: true })).total).toBe(1);
    expect((await searchDocument(parser, ast, 'münchen', { caseSensitive: true })).total).toBe(0);
  });
});

describe('deleted text', () => {
  it('is left out by default and returned, marked, with includeDeleted', async () => {
    const { parser, ast } = await open({ body: p('keep clause') + deleted('removed clause') });
    expect((await searchDocument(parser, ast, 'clause')).matches.map((h) => h.preview)).toEqual(['keep clause']);
    const withDeleted = await searchDocument(parser, ast, 'clause', { includeDeleted: true });
    expect(withDeleted.matches.map((h) => [h.preview, h.revision])).toEqual([['keep clause', undefined], ['removed clause', 'deleted']]);
  });
});

describe('a pattern that never finishes', () => {
  it('ends with an error inside the limit and the next search still works', async () => {
    const { parser, ast } = await open({ body: p(`${'a'.repeat(33)}b`) + p('fine') });
    const started = Date.now();
    await expect(searchDocument(parser, ast, '(a+)+$', { regex: true, timeoutMs: 300 })).rejects.toMatchObject({ code: 'E_QUOTA' });
    expect(Date.now() - started).toBeLessThan(3000);
    expect((await searchDocument(parser, ast, 'fine')).total).toBe(1);
    expect((await searchDocument(parser, ast, 'fi.e', { regex: true })).total).toBe(1);
  });
});

describe('a table inside a table cell', () => {
  it('is found under the address of the cell that holds it, once', async () => {
    const inner = (text: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr>${cell(p(text))}</w:tr></w:tbl>`;
    const { parser, ast } = await open({
      body: `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell(p('outer') + inner('deep one') + inner(`deep two ${inner('deepest').replace(/<w:tbl>/, '<w:tbl>')}`.replace(/deep two .*$/, 'deep two')))}</w:tr></w:tbl>`,
    });
    for (const q of ['outer', 'deep one', 'deep two']) {
      const r = await searchDocument(parser, ast, q);
      expect(r.total, q).toBe(1);
      expect(r.matches[0].cell, q).toMatch(/^t_[0-9A-F]{8}:r1c1/);
    }
  });
});
