/**
 * A new table row takes the formatting of the row it is added after and none of its content, as in Word. Copied
 * bookmarks, comment anchors and tracked changes repeated their ids, so the document could not be saved.
 */
import { describe, expect, it } from 'vitest';
import { DocxParser, OperationEngine, validateDocxBuffer } from '@attentionform/astra-engine';
import { inlinePicture, makeDocx } from '../helpers/make-docx';

const by = 'w:author="A" w:date="2026-01-01T00:00:00Z"';
const t = (text: string) => `<w:t xml:space="preserve">${text}</w:t>`;
const run = (content: string, properties = '') => `<w:r>${properties ? `<w:rPr>${properties}</w:rPr>` : ''}${content}</w:r>`;
const ITALIC = '<w:i/><w:color w:val="1F4E79"/>';

async function addRow(cell: string, cells: string[] = ['Added'], extra: Record<string, unknown> = {}) {
  const body =
    '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>' +
    `<w:tr>${cell}</w:tr></w:tbl><w:p/>`;
  const parser = new DocxParser(
    makeDocx({
      body,
      logo: true,
      footnotes: '<w:footnote w:id="1"><w:p><w:r><w:t>n</w:t></w:r></w:p></w:footnote>',
      comments: `<w:comment w:id="0" ${by}><w:p><w:r><w:t>c</w:t></w:r></w:p></w:comment>`,
    }),
  );
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const table = ast.sections[0].nodes[0].id;
  const out = await engine.executeBatch({ operations: [{ action: 'table', operation: 'addRow', target: table, cells, ...extra }] as never });
  expect(out.success, JSON.stringify(out.errors)).toBe(true);
  const rows = () => parser.readDocumentXml().match(/<w:tr[\s>][\s\S]*?<\/w:tr>/g)!;
  return { parser, engine, table, rows };
}

const tc = (content: string, tcPr = '') => `<w:tc>${tcPr}<w:p>${content}</w:p></w:tc>`;

const CONTENT: Array<[name: string, content: string]> = [
  ['a footnote mark', run(t('Item'), ITALIC) + run('<w:footnoteReference w:id="1"/>')],
  ['a bookmark', `<w:bookmarkStart w:id="7" w:name="mark"/>${run(t('Item'), ITALIC)}<w:bookmarkEnd w:id="7"/>`],
  ['a comment', `<w:commentRangeStart w:id="0"/>${run(t('Item'), ITALIC)}<w:commentRangeEnd w:id="0"/>${run('<w:commentReference w:id="0"/>')}`],
  ['tracked changes', `<w:del w:id="11" ${by}><w:r><w:delText>old</w:delText></w:r></w:del><w:ins w:id="12" ${by}>${run(t('new'), ITALIC)}</w:ins>`],
  ['a picture', run(t('Item'), ITALIC) + run(inlinePicture())],
  [
    'a field',
    run('<w:fldChar w:fldCharType="begin"/>') + run('<w:instrText xml:space="preserve"> PAGE </w:instrText>') +
      run('<w:fldChar w:fldCharType="separate"/>') + run(t('4'), ITALIC) + run('<w:fldChar w:fldCharType="end"/>'),
  ],
  ['a content control', `<w:sdt><w:sdtPr><w:id w:val="55"/></w:sdtPr><w:sdtContent>${run(t('Yes'), ITALIC)}</w:sdtContent></w:sdt>`],
  ['a tab and a line break', run(t('a') + '<w:tab/>' + t('b') + '<w:br/>', ITALIC)],
];

describe('addRow', () => {
  it.each(CONTENT)('does not copy %s into the new row', async (_name, content) => {
    const doc = await addRow(tc(content));
    const [, added] = doc.rows();
    const inside = added.replace(/<w:tcPr>[\s\S]*?<\/w:tcPr>|<w:trPr>[\s\S]*?<\/w:trPr>|<w:pPr>[\s\S]*?<\/w:pPr>|<w:rPr>[\s\S]*?<\/w:rPr>/g, '');
    expect(inside.replace(/ [\w:]+="[^"]*"/g, '')).toBe('<w:tr><w:tc><w:p><w:r><w:t>Added</w:t></w:r></w:p></w:tc></w:tr>');
    expect(added).toContain('<w:color w:val="1F4E79"/>');
    expect((await validateDocxBuffer(doc.parser.rezip())).errors).toEqual([]);
  });

  it('keeps cell and paragraph formatting, without the revision marks on them', async () => {
    const doc = await addRow(
      `<w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/><w:shd w:val="clear" w:fill="FFF2CC"/><w:tcPrChange w:id="3" ${by}><w:tcPr/></w:tcPrChange></w:tcPr>` +
        `<w:p><w:pPr><w:jc w:val="right"/><w:rPr><w:ins w:id="4" ${by}/><w:b/></w:rPr></w:pPr></w:p></w:tc>`,
    );
    const [, added] = doc.rows();
    expect(added).toContain('w:fill="FFF2CC"');
    expect(added).toContain('<w:jc w:val="right"/>');
    expect(added).toMatch(/<w:r><w:rPr><w:b\/><\/w:rPr><w:t[^>]*>Added/);
    expect(added).not.toMatch(/tcPrChange|<w:ins /);
    expect((await validateDocxBuffer(doc.parser.rezip())).ok).toBe(true);
  });

  it('leaves an empty new cell its formatting for text typed into it later', async () => {
    const doc = await addRow(tc(run(t('Item'), ITALIC)), []);
    expect(doc.rows()[1]).not.toMatch(/<w:t[ >]/);
    const out = await doc.engine.executeBatch({
      operations: [{ action: 'table', operation: 'updateCell', target: doc.table, rowIndex: 2, columnIndex: 1, text: 'later' }] as never,
    });
    expect(out.success, JSON.stringify(out.errors)).toBe(true);
    expect(doc.rows()[1]).toMatch(/<w:r><w:rPr><w:i\/><w:color w:val="1F4E79"\/><\/w:rPr><w:t[^>]*>later/);
  });

  it('does not give plain new text the look of a link', async () => {
    const doc = await addRow(tc(`<w:hyperlink w:anchor="top">${run(t('Top'), '<w:rStyle w:val="Hyperlink"/>')}</w:hyperlink>`));
    expect(doc.rows()[1]).not.toMatch(/Hyperlink|w:hyperlink/);
  });

  it('takes row formatting but not the row id or a pending row change', async () => {
    const body =
      '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>' +
      `<w:tr xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="1A2B3C4D"><w:tblPrEx><w:jc w:val="center"/></w:tblPrEx>` +
      `<w:trPr><w:trHeight w:val="500"/><w:ins w:id="21" ${by}/></w:trPr>` +
      `<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>${'<w:p>' + run(t('Total')) + '</w:p>'}</w:tc></w:tr></w:tbl><w:p/>`;
    const parser = new DocxParser(makeDocx({ body }));
    const ast = await parser.getAST();
    const out = await new OperationEngine(ast, parser).executeBatch({
      operations: [{ action: 'table', operation: 'addRow', target: ast.sections[0].nodes[0].id, cells: ['Sum'] }] as never,
    });
    expect(out.success, JSON.stringify(out.errors)).toBe(true);
    const [, added] = parser.readDocumentXml().match(/<w:tr[\s>][\s\S]*?<\/w:tr>/g)!;
    expect(added).toContain('<w:tblPrEx><w:jc w:val="center"/></w:tblPrEx>');
    expect(added).toContain('<w:trHeight w:val="500"/>');
    expect(added).toContain('<w:gridSpan w:val="2"/>');
    expect(added).not.toMatch(/<w:ins |paraId="1A2B3C4D"/);
    expect((await validateDocxBuffer(parser.rezip())).errors).toEqual([]);
  });

  it('takes its look from the text a reader sees: not from hidden text or a nested table', async () => {
    const nested =
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p>' + run(t('inner'), '<w:b/>') + '</w:p></w:tc></w:tr></w:tbl>';
    const doc = await addRow(`<w:tc>${nested}<w:p>${run(t('secret'), '<w:vanish/>')}${run(t('outer'), '<w:i/>')}</w:p></w:tc>`);
    const added = doc.parser.readDocumentXml().match(/<w:r>(?:(?!<w:r>)[\s\S])*?Added/)![0];
    expect(added).toContain('<w:rPr><w:i/></w:rPr>');
  });

  it('adds a cell for a cell that a content control wraps', async () => {
    const doc = await addRow(`<w:sdt><w:sdtPr><w:id w:val="9"/></w:sdtPr><w:sdtContent>${tc(run(t('Item'), ITALIC))}</w:sdtContent></w:sdt>`);
    const added = doc.parser.readDocumentXml().match(/<w:tr[\s>](?:(?!<\/w:tr>)[\s\S])*Added(?:(?!<\/w:tr>)[\s\S])*<\/w:tr>/)?.[0];
    expect(added).toBeDefined();
    expect(added).not.toContain('w:sdt');
  });
});
