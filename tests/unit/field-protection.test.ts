/**
 * An edit never turns a field into plain text unless the caller asks. A field is a value Word keeps up to date, such
 * as a page number or a cross-reference; replacing it silently left a document that looked right until it changed.
 */
import { describe, expect, it } from 'vitest';
import { DocxParser, OperationEngine, validateDocxBuffer } from '@attentionform/astra-engine';
import { inlinePicture, makeDocx } from '../helpers/make-docx';

const t = (text: string) => `<w:t xml:space="preserve">${text}</w:t>`;
const run = (content: string) => `<w:r>${content}</w:r>`;
const complex = (instruction: string, result: string) =>
  run('<w:fldChar w:fldCharType="begin"/>') +
  run(`<w:instrText xml:space="preserve">${instruction}</w:instrText>`) +
  run('<w:fldChar w:fldCharType="separate"/>') +
  result +
  run('<w:fldChar w:fldCharType="end"/>');
const simple = (instruction: string, result: string) => `<w:fldSimple w:instr="${instruction}">${result}</w:fldSimple>`;
const link = (content: string) => `<w:hyperlink w:anchor="_Toc1" w:history="1">${content}</w:hyperlink>`;

const TITLE = run(t('2.4 Sample Overview (AB-2000)'));
const TAB = run('<w:tab/>');
const PAGE_REF = ' PAGEREF _Toc1 \\h ';

/** Shapes of a line in a table of contents, and of a cross-reference with no space before it. */
const ENTRIES: Array<[name: string, body: string]> = [
  ['the tab before the field', link(TITLE + TAB + complex(PAGE_REF, run(t('10'))))],
  ['the tab inside the field result', link(TITLE + complex(PAGE_REF, TAB + run(t('10'))))],
  ['the tab and the number in one run', link(TITLE + complex(PAGE_REF, run('<w:tab/>' + t('10'))))],
  ['no link', TITLE + TAB + complex(PAGE_REF, run(t('10')))],
  ['a simple field', TITLE + simple(PAGE_REF, TAB + run(t('10')))],
];

async function load(paragraph: string) {
  const parser = new DocxParser(makeDocx({ body: `<w:p>${paragraph}</w:p>` }));
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const node = ast.sections[0].nodes[0];
  const edit = (operation: Record<string, unknown>) => engine.executeBatch({ operations: [{ target: node.id, ...operation }] as never });
  const xml = () => parser.readDocumentXml();
  /** The XML without what a tracked change removed. */
  const live = () => xml().replace(/<w:del [\s\S]*?<\/w:del>/g, '');
  return { parser, node, text: node.metadata.text, edit, xml, live };
}

const hasField = (xml: string) => /<w:instrText[^>]*> PAGEREF|<w:fldSimple /.test(xml);

describe('renaming the last word of a contents line', () => {
  for (const tracked of [false, true]) {
    it.each(ENTRIES)(`keeps the tab and the field: %s (tracked: ${tracked})`, async (_name, body) => {
      const doc = await load(body);
      expect(doc.text).toBe('2.4 Sample Overview (AB-2000)\t10');
      const out = await doc.edit({ action: 'replace', text: doc.text.replace('AB-2000', 'AB2000'), trackChanges: tracked });
      expect(out.success, JSON.stringify(out.errors)).toBe(true);
      expect(hasField(doc.live())).toBe(true);
      expect(doc.live()).toContain('<w:tab/>');
      expect((await validateDocxBuffer(doc.parser.rezip())).errors).toEqual([]);
    });
  }
});

describe('renaming a word that touches a cross-reference', () => {
  it.each([false, true])('keeps the field when no space stands before it (tracked: %s)', async (tracked) => {
    const doc = await load(run(t('see Table')) + complex(' REF _Ref1 \\h ', run(t('3'))) + run(t(' below')));
    const out = await doc.edit({ action: 'replace', text: 'see Figure3 below', trackChanges: tracked });
    expect(out.success, JSON.stringify(out.errors)).toBe(true);
    expect(doc.live()).toContain(' REF _Ref1');
    expect(doc.live()).toContain('>3<');
    expect((await validateDocxBuffer(doc.parser.rezip())).errors).toEqual([]);
  });
});

describe('an edit that would remove a field', () => {
  const SENTENCE = run(t('As shown on page ')) + complex(' PAGEREF _Toc1 ', run(t('10'))) + run(t(', sales grew.'));
  const SIMPLE_SENTENCE = run(t('As shown on page ')) + simple(' PAGEREF _Toc1 ', run(t('10'))) + run(t(', sales grew.'));

  it.each([
    ['complex', SENTENCE, false],
    ['complex', SENTENCE, true],
    ['simple', SIMPLE_SENTENCE, false],
    ['simple', SIMPLE_SENTENCE, true],
  ])('is refused and changes nothing (%s field, tracked: %s)', async (_kind, body, tracked) => {
    const doc = await load(body as string);
    const before = doc.xml();
    const out = await doc.edit({ action: 'replace', text: doc.text.replace('10', '12'), trackChanges: tracked });
    expect(out.success).toBe(false);
    expect(JSON.stringify(out.errors)).toMatch(/would remove the PAGEREF field, shown as \\?"10\\?".*removeFields: true/);
    expect(doc.xml()).toBe(before);
  });

  it.each([false, true])('goes through with removeFields (tracked: %s)', async (tracked) => {
    for (const body of [SENTENCE, SIMPLE_SENTENCE]) {
      const doc = await load(body);
      const out = await doc.edit({ action: 'replace', text: doc.text.replace('10', '12'), removeFields: true, trackChanges: tracked });
      expect(out.success, JSON.stringify(out.errors)).toBe(true);
      expect(hasField(doc.live())).toBe(false);
      expect(doc.live()).toContain('12');
      expect((await validateDocxBuffer(doc.parser.rezip())).errors).toEqual([]);
    }
  });

  it('accepts removeFields nested in params', async () => {
    const doc = await load(SENTENCE);
    const out = await doc.edit({ action: 'replace', text: doc.text, params: { text: doc.text.replace('10', '12'), removeFields: true } });
    expect(out.success, JSON.stringify(out.errors)).toBe(true);
    expect(hasField(doc.xml())).toBe(false);
  });

  const REFERENCE = run(t('See ')) + complex(' REF _Ref1 ', run(t('Table 3'))) + run(t(' below.'));

  it.each([false, true])('covers a change to part of the field text, then replaces all of the field (tracked: %s)', async (tracked) => {
    for (const next of ['See Table 4 below.', 'See Figure 3 below.', 'See Table  3 below.', 'See Chart 9, below.', 'See below.']) {
      const doc = await load(REFERENCE);
      const refused = await doc.edit({ action: 'replace', text: next, trackChanges: tracked });
      expect(refused.success, next).toBe(false);
      expect(JSON.stringify(refused.errors)).toMatch(/would (change|remove) the REF field, shown as .*removeFields: true/);
      const asked = await doc.edit({ action: 'replace', text: next, trackChanges: tracked, removeFields: true });
      expect(asked.success, `${next}: ${JSON.stringify(asked.errors)}`).toBe(true);
      expect(doc.live()).not.toMatch(/instrText|fldChar/);
      expect(doc.live().replace(/<[^>]+>/g, '')).toBe(next);
      expect((await validateDocxBuffer(doc.parser.rezip())).errors).toEqual([]);
    }
  });

  it('keeps a delete of part of a field refused', async () => {
    const doc = await load(REFERENCE);
    const out = await doc.edit({ action: 'trackedChange', operation: 'delete', text: 'Table' });
    expect(out.success).toBe(false);
    expect(JSON.stringify(out.errors)).toMatch(/cuts through field.*delete all of the text of the field or none of it/);
  });

  it('leaves a second field alone when only one is to be replaced', async () => {
    const doc = await load(REFERENCE + run(t(' Page ')) + complex(' PAGE ', run(t('7'))));
    const out = await doc.edit({ action: 'replace', text: 'See Table 4 below. Page 7', removeFields: true });
    expect(out.success, JSON.stringify(out.errors)).toBe(true);
    expect(doc.xml()).not.toContain(' REF ');
    expect(doc.xml()).toContain(' PAGE ');
  });

  it('names a field that shows no text', async () => {
    const doc = await load(run(t('alpha be')) + complex(' XE "beta" ', '') + run(t('ta gamma')));
    const out = await doc.edit({ action: 'replace', text: 'alpha one gamma' });
    expect(out.success).toBe(false);
    expect(JSON.stringify(out.errors)).toMatch(/would remove the XE field, which shows no text/);
  });

  it('is not triggered by text added or changed next to a field', async () => {
    const edits: Array<(text: string) => string> = [
      (text) => `Note: ${text}`,
      (text) => `${text} Costs fell.`,
      (text) => text.replace('page ', 'page no. '),
      (text) => text.replace(', sales grew', '; sales rose'),
      (text) => text.replace('10,', '10 and earlier,'),
    ];
    for (const edit of edits) {
      const doc = await load(SENTENCE);
      const out = await doc.edit({ action: 'replace', text: edit(doc.text) });
      expect(out.success, `${edit(doc.text)}: ${JSON.stringify(out.errors)}`).toBe(true);
      expect(hasField(doc.xml()), edit(doc.text)).toBe(true);
      expect(doc.parser.readDocumentXml()).toContain('>10<');
    }
  });

  it.each([
    ['a tracked delete of the paragraph', { action: 'delete', trackChanges: true }],
    ['a tracked delete of the field text', { action: 'trackedChange', operation: 'delete', text: '10' }],
    ['a delete of the paragraph', { action: 'delete', trackChanges: false }],
  ])('is not needed for %s: a delete asks for the removal', async (_name, operation) => {
    const doc = await load(SENTENCE);
    const out = await doc.edit(operation);
    expect(out.success, JSON.stringify(out.errors)).toBe(true);
  });
});

describe('a table cell with a field', () => {
  const cell = (content: string) => `<w:tc><w:p>${content}</w:p></w:tc>`;
  async function table(content: string) {
    const body =
      '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>' +
      `<w:tr>${content}</w:tr></w:tbl><w:p/>`;
    const parser = new DocxParser(makeDocx({ body }));
    const ast = await parser.getAST();
    const engine = new OperationEngine(ast, parser);
    const id = ast.sections[0].nodes[0].id;
    const update = (extra: Record<string, unknown>) =>
      engine.executeBatch({ operations: [{ action: 'table', operation: 'updateCell', target: id, row: 1, col: 1, ...extra }] as never });
    const replace = (extra: Record<string, unknown>) =>
      engine.executeBatch({ operations: [{ action: 'replace', target: `${id}:r1c1`, ...extra }] as never });
    return { parser, update, replace, xml: () => parser.readDocumentXml() };
  }
  const DATE = complex(' DATE ', run(t('1 May')));

  it('is protected from updateCell and from replace on the cell address', async () => {
    for (const write of ['update', 'replace'] as const) {
      const doc = await table(cell(DATE));
      const before = doc.xml();
      const out = await doc[write]({ text: '2 June' });
      expect(out.success).toBe(false);
      expect(JSON.stringify(out.errors)).toMatch(/would (remove|change) the DATE field/);
      expect(doc.xml()).toBe(before);
      const asked = await doc[write]({ text: '2 June', removeFields: true });
      expect(asked.success, JSON.stringify(asked.errors)).toBe(true);
      expect(doc.xml()).not.toContain('instrText');
    }
  });

  it('is left as it was when the field is in a later paragraph of the cell', async () => {
    const doc = await table(`<w:tc><w:p>${run(t('Signed'))}</w:p><w:p>${DATE}</w:p></w:tc>`);
    const before = doc.xml();
    const out = await doc.update({ text: 'Approved' });
    expect(out.success).toBe(false);
    expect(doc.xml()).toBe(before);
  });
});

describe('a caption with a numbering field', () => {
  const caption = (label: string, field: string) =>
    `<w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr><w:bookmarkStart w:id="3" w:name="_Ref9"/>${run(t(`${label} `))}${field}<w:bookmarkEnd w:id="3"/>${run(t(': Sales by region'))}</w:p>`;
  const TABLE =
    '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>' +
    '<w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>';
  const styles = '<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/></w:style>';
  const CASES = [
    { owner: 'table', label: 'Table', body: (c: string) => `${c}${TABLE}<w:p/>` },
    { owner: 'image', label: 'Figure', body: (c: string) => `<w:p>${run(inlinePicture())}</w:p>${c}<w:p/>` },
  ] as const;

  for (const { owner, label, body } of CASES) {
    for (const [kind, make] of [['complex', complex], ['simple', simple]] as const) {
      it(`keeps the number when the ${owner} caption keeps its label, and asks before dropping it (${kind} field)`, async () => {
        const parser = new DocxParser(makeDocx({ body: body(caption(label, make(` SEQ ${label} `, run(t('1'))))), styles, logo: true }));
        const ast = await parser.getAST();
        const engine = new OperationEngine(ast, parser);
        const target = ast.sections[0].nodes.find((node) => node.type === (owner === 'table' ? 'table' : 'image'))!.id;
        const set = (captionText: string, extra: Record<string, unknown> = {}) =>
          engine.executeBatch({ operations: [{ action: owner, operation: 'setCaption', target, captionText, ...extra }] as never });
        const xml = () => parser.readDocumentXml();

        const kept = await set(`${label} 1: Revenue by region`);
        expect(kept.success, JSON.stringify(kept.errors)).toBe(true);
        expect(xml()).toMatch(new RegExp(`SEQ ${label}`));
        expect(xml()).toContain('Revenue');

        const before = xml();
        const refused = await set('Revenue totals');
        expect(refused.success).toBe(false);
        expect(JSON.stringify(refused.errors)).toMatch(/the SEQ field/);
        expect(xml()).toBe(before);

        const asked = await set('Revenue totals', { removeFields: true });
        expect(asked.success, JSON.stringify(asked.errors)).toBe(true);
        expect(xml()).not.toMatch(/SEQ|fldSimple/);
        expect(xml().replace(/<[^>]+>/g, '')).toContain('Revenue totals');
        expect(xml()).toContain('w:name="_Ref9"');
        expect((await validateDocxBuffer(parser.rezip())).errors).toEqual([]);
      });
    }
  }
});
