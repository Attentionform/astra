/** The comparison helper must catch every kind of change, and must not report what is not a change. */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { contentDifferences, shapeDifferences, untouchedDifferences, unusedEntries } from '../helpers/same-content';
import { inlinePicture, makeDocx, PIXEL, type DocxParts } from '../helpers/make-docx';

const STYLE = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:sz w:val="32"/></w:rPr></w:style>';
const NOTE = '<w:footnote w:id="1"><w:p><w:r><w:t>Source: annual report</w:t></w:r></w:p></w:footnote>';
const PARAGRAPH =
  '<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr><w:t xml:space="preserve">Total fee </w:t></w:r>' +
  '<w:r><w:t>payable</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>';
const TABLE =
  '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
  '<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
const LOGO = `<w:p><w:r>${inlinePicture()}</w:r></w:p>`;

const base: DocxParts = { body: PARAGRAPH + TABLE + LOGO, styles: STYLE, footnotes: NOTE, logo: true };
const original = makeDocx(base);
const variant = (from: string, to: string, parts: DocxParts = base): Buffer => {
  const next: DocxParts = { ...parts };
  let replaced = false;
  for (const key of ['body', 'styles', 'footnotes'] as const) {
    const value = next[key];
    if (value?.includes(from)) {
      next[key] = value.replace(from, to);
      replaced = true;
      break;
    }
  }
  if (!replaced) throw new Error(`variant text not found: ${from}`);
  return makeDocx(next);
};

describe('content comparison detects a change in', () => {
  const changes: Array<[string, string, string]> = [
    ['text', '<w:t>payable</w:t>', '<w:t>paid</w:t>'],
    ['a significant space', 'Total fee </w:t>', 'Total fee</w:t>'],
    ['a space that is no longer preserved', '<w:t xml:space="preserve">Total fee </w:t>', '<w:t>Total fee </w:t>'],
    ['run formatting', '<w:color w:val="FF0000"/>', '<w:color w:val="0000FF"/>'],
    ['a removed run property', '<w:b/>', ''],
    ['paragraph formatting', '<w:jc w:val="left"/>', '<w:jc w:val="center"/>'],
    ['the paragraph style', '<w:pStyle w:val="Heading1"/>', ''],
    ['a style definition', '<w:sz w:val="32"/>', '<w:sz w:val="28"/>'],
    ['a table property', '<w:tblW w:w="4000" w:type="dxa"/>', '<w:tblW w:w="5000" w:type="pct"/>'],
    ['a cell property', '<w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>a', '<w:tcW w:w="2500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>a'],
    ['the column grid', '<w:gridCol w:w="2000"/>', '<w:gridCol w:w="2400"/>'],
    ['footnote text', 'annual report', 'interim report'],
    ['block order', PARAGRAPH + TABLE, TABLE + PARAGRAPH],
    ['a missing block', TABLE, ''],
    ['the place of a footnote mark', '<w:r><w:t>payable</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r>', '<w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:t>payable</w:t></w:r>'],
    ['a leftover revision', '<w:r><w:t>payable</w:t></w:r>', '<w:ins w:id="5" w:author="A"><w:r><w:t>payable</w:t></w:r></w:ins>'],
    ['a tab turned into text', '<w:t>payable</w:t>', '<w:tab/><w:t>payable</w:t>'],
  ];
  for (const [what, from, to] of changes) {
    it(what, () => {
      expect(contentDifferences(original, variant(from, to))).not.toEqual([]);
    });
  }

  it('what a picture points at', () => {
    const zip = new AdmZip(original);
    zip.updateFile('word/media/logo.png', Buffer.concat([PIXEL, Buffer.from([0])]));
    expect(contentDifferences(original, zip.toBuffer())).not.toEqual([]);
  });

  it('what a link points at, but not its relationship number', () => {
    const linked = (url: string, id: string) => {
      const zip = new AdmZip(makeDocx({ ...base, body: base.body + `<w:p><w:hyperlink r:id="${id}"><w:r><w:t>site</w:t></w:r></w:hyperlink></w:p>` }));
      const rels = zip.readAsText('word/_rels/document.xml.rels');
      const rel = `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${url}" TargetMode="External"/>`;
      zip.updateFile('word/_rels/document.xml.rels', Buffer.from(rels.replace('</Relationships>', `${rel}</Relationships>`)));
      return zip.toBuffer();
    };
    expect(contentDifferences(linked('https://example.com/a', 'rId9'), linked('https://example.com/b', 'rId9'))).not.toEqual([]);
    expect(contentDifferences(linked('https://example.com/a', 'rId9'), linked('https://example.com/a', 'rId12'))).toEqual([]);
  });

  it('the section settings', () => {
    const changed = makeDocx({ ...base, body: base.body + '<w:p><w:pPr><w:sectPr><w:cols w:num="2"/></w:sectPr></w:pPr></w:p>' });
    expect(contentDifferences(original, changed)).not.toEqual([]);
  });
});

describe('content comparison ignores what does not change meaning', () => {
  const same: Array<[string, string, string]> = [
    ['rsid attributes', '<w:p><w:pPr>', '<w:p w:rsidR="00AB12CD"><w:pPr>'],
    ['text split over equally formatted runs', '<w:r><w:t>payable</w:t></w:r>', '<w:r><w:t>pay</w:t></w:r><w:r><w:t>able</w:t></w:r>'],
    ['property order', '<w:b/><w:color w:val="FF0000"/>', '<w:color w:val="FF0000"/><w:b/>'],
    ['a toggle written with a value', '<w:b/>', '<w:b w:val="true"/>'],
    ['empty property containers', '<w:r><w:t>payable</w:t></w:r>', '<w:r><w:rPr></w:rPr><w:t>payable</w:t></w:r>'],
    ['proofing marks', '<w:r><w:t>payable</w:t></w:r>', '<w:proofErr w:type="spellStart"/><w:r><w:t>payable</w:t></w:r>'],
  ];
  for (const [what, from, to] of same) {
    it(what, () => {
      expect(contentDifferences(original, variant(from, to))).toEqual([]);
    });
  }

  it('note ids', () => {
    const renumbered = makeDocx({ ...base, body: base.body.replace('w:id="1"', 'w:id="7"'), footnotes: NOTE.replace('w:id="1"', 'w:id="7"') });
    expect(contentDifferences(original, renumbered)).toEqual([]);
  });

  it('a style added by the edit, only when asked to', () => {
    const added = makeDocx({ ...base, styles: STYLE + STYLE.replace('Heading1', 'TOC1') });
    expect(contentDifferences(original, added)).toEqual(['word/styles.xml style:TOC1: added']);
    expect(contentDifferences(original, added, { allowAddedDefinitions: true })).toEqual([]);
  });

  it('an empty header added by the edit, only when asked to', () => {
    const empty = makeDocx({ ...base, header: '<w:p/>' });
    expect(contentDifferences(original, empty)).not.toEqual([]);
    expect(contentDifferences(original, empty, { allowAddedDefinitions: true })).toEqual([]);
    const filled = makeDocx({ ...base, header: '<w:p><w:r><w:t>Draft</w:t></w:r></w:p>' });
    expect(contentDifferences(original, filled, { allowAddedDefinitions: true })).not.toEqual([]);
  });
});

describe('unused entries', () => {
  it('are reported when a footnote or picture is no longer referenced', () => {
    expect(unusedEntries(original)).toEqual([]);
    const orphaned = makeDocx({ ...base, body: PARAGRAPH.replace('<w:r><w:footnoteReference w:id="1"/></w:r>', '') + TABLE });
    expect(unusedEntries(orphaned)).toEqual(expect.arrayContaining(['footnote 1', expect.stringContaining('relationship to image')]));
    expect(contentDifferences(original, orphaned).join('\n')).toContain('unused entry left behind: footnote 1');
  });
});

describe('untouched content', () => {
  const changedParts = ['word/document.xml'];

  it('accepts a paragraph id that was added', () => {
    const withIds = variant('<w:p><w:pPr>', '<w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="1A2B3C4D"><w:pPr>');
    expect(untouchedDifferences(original, withIds, { changedParts })).toEqual([]);
  });

  it('reports reordered properties even though they mean the same', () => {
    const reordered = variant('<w:b/><w:color w:val="FF0000"/>', '<w:color w:val="FF0000"/><w:b/>');
    expect(untouchedDifferences(original, reordered, { changedParts })).toEqual([expect.stringContaining('block 0 changed')]);
    expect(untouchedDifferences(original, reordered, { changedParts, touched: (i) => i === 0 })).toEqual([]);
  });

  it('reports a part that was rewritten without being named', () => {
    const styles = variant('<w:sz w:val="32"/>', '<w:sz w:val="28"/>');
    expect(untouchedDifferences(original, styles, { changedParts })).toEqual(['word/styles.xml: bytes changed']);
  });
});

describe('visible shape', () => {
  it('sees text, formatting, merge shape and column widths', () => {
    expect(shapeDifferences(original, original)).toEqual([]);
    expect(shapeDifferences(original, variant('<w:t>payable</w:t>', '<w:t>paid</w:t>'))).not.toEqual([]);
    expect(shapeDifferences(original, variant('<w:b/>', ''))).not.toEqual([]);
    expect(shapeDifferences(original, variant('<w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>a', '<w:tcW w:w="2000" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>a'))).not.toEqual([]);
    expect(shapeDifferences(original, variant('<w:gridCol w:w="2000"/>', '<w:gridCol w:w="2015"/>'))).toEqual([]);
    expect(shapeDifferences(original, variant('<w:gridCol w:w="2000"/>', '<w:gridCol w:w="2100"/>'))).not.toEqual([]);
  });

  it('shows deleted text as gone', () => {
    const deleted = variant('<w:r><w:t>payable</w:t></w:r>', '<w:del w:id="9" w:author="A"><w:r><w:delText>payable</w:delText></w:r></w:del>');
    expect(shapeDifferences(variant('<w:r><w:t>payable</w:t></w:r>', ''), deleted)).toEqual([]);
  });
});
