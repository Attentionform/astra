import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine } from '@attentionform/astra-engine';
import { makeDocx } from '../helpers/make-docx';

const style = (id: string, name: string, extra = '', basedOn = ''): string =>
  `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/>${basedOn ? `<w:basedOn w:val="${basedOn}"/>` : ''}${extra}</w:style>`;
const STYLES =
  style('Normal', 'Normal') +
  style('Heading1', 'heading 1', '<w:pPr><w:outlineLvl w:val="0"/></w:pPr>', 'Normal') +
  style('Heading2', 'heading 2', '<w:pPr><w:outlineLvl w:val="1"/></w:pPr>', 'Normal') +
  style('Heading3', 'heading 3', '<w:pPr><w:outlineLvl w:val="2"/></w:pPr>', 'Normal');
const p = (text: string, pPr = ''): string => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const heading = (text: string, level: number): string => p(text, `<w:pStyle w:val="Heading${level}"/>`);

async function run(body: string, ops: unknown[], styles = STYLES): Promise<{ xml: string; result: any; styles: string }> {
  const parser = new DocxParser(makeDocx({ body, styles }));
  const ast = await parser.getAST();
  const result: any = await new OperationEngine(ast, parser).executeBatch({ operations: ops } as never);
  const zip = new AdmZip(parser.rezip());
  return { xml: zip.readAsText('word/document.xml'), result, styles: zip.readAsText('word/styles.xml') };
}
const toc = (levels = 3) => [{ action: 'field', operation: 'insertTOC', levels }];
/** The entries of the generated table of contents: [level, text]. */
function entries(xml: string): Array<[number, string]> {
  const out: Array<[number, string]> = [];
  for (const m of xml.matchAll(/<w:pStyle w:val="TOC(\d)"\/>[\s\S]*?<w:hyperlink [^>]*>([\s\S]*?)<\/w:hyperlink>/g)) {
    out.push([Number(m[1]), [...m[2].matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((t) => t[1]).slice(0, 1).join('')]);
  }
  return out;
}

describe('a document without headings gets no invented entries (row 1)', () => {
  it('fails with E_VALIDATION and a remedy, and the file is not changed', async () => {
    const { xml, result } = await run(p('Just text') + p('More text'), toc());
    expect(result.success).toBe(false);
    expect(JSON.stringify(result.errors)).toMatch(/E_VALIDATION/);
    expect(JSON.stringify(result.errors)).toMatch(/heading/i);
    expect(xml).not.toContain('Key Findings');
    expect(xml).not.toContain('Executive Summary');
    expect(xml).not.toContain('TOC1');
  });
});

describe('every kind of heading is found (row 2)', () => {
  it('a heading style, a style based on one, a direct outline level, an outline level in a style, and a localised style', async () => {
    const styles =
      STYLES +
      style('MyHeading', 'My Heading', '', 'Heading2') +
      style('Outlined', 'Outlined', '<w:pPr><w:outlineLvl w:val="2"/></w:pPr>', 'Normal') +
      style('berschrift1', 'heading 1', '<w:pPr><w:outlineLvl w:val="0"/></w:pPr>', 'Normal') +
      style('Kopf', 'Überschrift 4', '', 'Normal');
    const body =
      heading('Plain one', 1) +
      p('Derived two', '<w:pStyle w:val="MyHeading"/>') +
      p('Direct level two', '<w:outlineLvl w:val="1"/>') +
      p('Style outline three', '<w:pStyle w:val="Outlined"/>') +
      p('Localised one', '<w:pStyle w:val="berschrift1"/>') +
      p('Body text') +
      p('Level nine only', '<w:outlineLvl w:val="8"/>') +
      p('Body outline level', '<w:pStyle w:val="Heading1"/><w:outlineLvl w:val="9"/>');
    const { xml, result } = await run(body, toc(9), styles);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    expect(entries(xml)).toEqual([
      [1, 'Plain one'], [2, 'Derived two'], [2, 'Direct level two'], [3, 'Style outline three'], [1, 'Localised one'], [9, 'Level nine only'],
    ]);
  });

  it('only the requested levels are listed, up to level 9', async () => {
    const body = Array.from({ length: 3 }, (_, i) => heading(`H${i + 1}`, i + 1)).join('');
    expect(entries((await run(body, toc(2))).xml).map((e) => e[1])).toEqual(['H1', 'H2']);
    expect(entries((await run(body, toc(9))).xml).map((e) => e[1])).toEqual(['H1', 'H2', 'H3']);
  });

  it('a heading in a table cell and one in a content control are listed, an empty heading is not', async () => {
    const body =
      heading('Top', 1) +
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${heading('In a table', 2)}</w:tc></w:tr></w:tbl>` +
      `<w:sdt><w:sdtPr/><w:sdtContent>${heading('In a control', 2)}</w:sdtContent></w:sdt>` +
      heading('', 2) +
      p('   ', '<w:pStyle w:val="Heading2"/>');
    const { xml, result } = await run(body, toc());
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    expect(entries(xml).map((e) => e[1])).toEqual(['Top', 'In a table', 'In a control']);
  });

  it('a heading inserted earlier in the same batch is listed', async () => {
    const parser = new DocxParser(makeDocx({ body: p('Intro'), styles: STYLES }));
    const ast: any = await parser.getAST();
    const first = ast.sections[0].nodes[0].id;
    const result: any = await new OperationEngine(ast, parser).executeBatch({
      operations: [
        { action: 'insert', type: 'paragraph', anchor: first, position: 'after', text: 'Added heading', params: { style: 'Heading 1' } },
        { action: 'field', operation: 'insertTOC', levels: 3 },
      ],
    } as never);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    expect(entries(new AdmZip(parser.rezip()).readAsText('word/document.xml')).map((e) => e[1])).toEqual(['Added heading']);
  });
});

describe('the entries are written the way Word writes them', () => {
  const body = heading('One', 1) + heading('Two', 2) + heading('Three', 3);

  it('tabs come before the indent in the paragraph properties (row 11)', async () => {
    const { xml } = await run(body, toc());
    const properties = [...xml.matchAll(/<w:pPr><w:pStyle w:val="TOC[23]"\/>([\s\S]*?)<\/w:pPr>/g)].map((m) => m[1]);
    expect(properties).toHaveLength(2);
    for (const inner of properties) expect(inner.indexOf('<w:tabs>')).toBeLessThan(inner.indexOf('<w:ind '));
  });

  it('the heading and entry styles are added when the document has none, and kept when it has them (row 12)', async () => {
    const added = (await run(body, toc())).styles;
    for (const id of ['TOCHeading', 'TOC1', 'TOC2', 'TOC3']) expect(added, id).toContain(`w:styleId="${id}"`);
    expect(added).not.toContain('w:styleId="TOC4"');
    const own = STYLES + style('TOC1', 'toc 1', '<w:pPr><w:spacing w:after="777"/></w:pPr>', 'Normal');
    const kept = (await run(body, toc(), own)).styles;
    expect(kept.match(/w:styleId="TOC1"/g)).toHaveLength(1);
    expect(kept).toContain('w:after="777"');
    expect(kept).toContain('w:styleId="TOC2"');
  });

  it('the field is marked dirty and sits in the table-of-contents gallery wrapper (row 13)', async () => {
    const { xml } = await run(body, toc());
    expect(xml).toMatch(/<w:fldChar [^>]*w:fldCharType="begin"[^>]*w:dirty="true"|<w:fldChar [^>]*w:dirty="true"[^>]*w:fldCharType="begin"/);
    expect(xml).toMatch(/<w:sdt><w:sdtPr>[\s\S]*?<w:docPartGallery w:val="Table of Contents"\/>[\s\S]*?<\/w:sdtPr><w:sdtContent>/);
    const inner = /<w:sdtContent>([\s\S]*?)<\/w:sdtContent>/.exec(xml)![1];
    expect(inner).toContain('w:val="TOCHeading"');
    expect(inner).toContain('TOC \\o');
  });
});

describe('where the page numbers come from', () => {
  it('a table of contents written by the engine says its numbers are estimates, not a renderer result', async () => {
    const parser = new DocxParser(makeDocx({ body: heading('One', 1) + p('text') + heading('Two', 1), styles: STYLES }));
    const ast: any = await parser.getAST();
    const result: any = await new OperationEngine(ast, parser).executeBatch({ operations: toc() } as never);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    const nodes = ast.sections.flatMap((s: any) => s.nodes).filter((n: any) => String(n.id).startsWith('toc_'));
    expect(nodes.length).toBeGreaterThan(1);
    for (const node of nodes) {
      expect(node.metadata.tocPageSource).toBe('estimate');
      expect(node.metadata.tocPageEstimate).toBe(true);
    }
  });
});

describe('review: the table of contents is one block (anchors, deletes)', () => {
  async function withToc() {
    const parser = new DocxParser(makeDocx({ body: heading('Alpha', 1) + p('Text') + heading('Beta', 1) + p('More'), styles: STYLES }));
    const ast = await parser.getAST();
    const engine = new OperationEngine(ast, parser);
    const made: any = await engine.executeBatch({ operations: toc() } as never);
    expect(made.success, JSON.stringify(made.errors)).toBe(true);
    const nodes = ast.sections.flatMap((s) => s.nodes);
    const inToc = nodes.filter((n) => (n.xml as Element).parentNode && ((n.xml as Element).parentNode as Element).nodeName === 'w:sdtContent');
    expect(inToc.length).toBeGreaterThan(2);
    const xml = () => new AdmZip(parser.rezip()).readAsText('word/document.xml');
    return { parser, ast, engine, inToc, xml };
  }
  /** The text of the content of the table-of-contents control, and what is outside it. */
  const split = (xml: string) => {
    const open = xml.indexOf('<w:sdt>');
    const close = xml.indexOf('</w:sdt>');
    return { before: xml.slice(0, open), inside: xml.slice(open, close), after: xml.slice(close) };
  };

  it('inserting before the first entry puts the paragraph before the control, not inside it', async () => {
    const t = await withToc();
    const r: any = await t.engine.executeBatch({ operations: [{ action: 'insert', type: 'paragraph', anchor: t.inToc[0].id, position: 'before', text: 'BEFORE_TOC' }] } as never);
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    const parts = split(t.xml());
    expect(parts.before).toContain('BEFORE_TOC');
    expect(parts.inside).not.toContain('BEFORE_TOC');
  });

  it('inserting after the last entry puts the paragraph after the control, not inside it', async () => {
    const t = await withToc();
    const last = t.inToc[t.inToc.length - 1];
    const r: any = await t.engine.executeBatch({ operations: [{ action: 'insert', type: 'paragraph', anchor: last.id, position: 'after', text: 'AFTER_TOC' }] } as never);
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    const parts = split(t.xml());
    expect(parts.after).toContain('AFTER_TOC');
    expect(parts.inside).not.toContain('AFTER_TOC');
    // Two inserts after the same entry keep their order.
    const r2: any = await t.engine.executeBatch({ operations: [{ action: 'insert', type: 'paragraph', anchor: last.id, position: 'after', text: 'SECOND' }] } as never);
    expect(r2.success, JSON.stringify(r2.errors)).toBe(true);
    expect(split(t.xml()).inside).not.toContain('SECOND');
  });

  it('inserting between entries is refused, because Word would drop the paragraph at the next update', async () => {
    const t = await withToc();
    const r: any = await t.engine.executeBatch({ operations: [{ action: 'insert', type: 'paragraph', anchor: t.inToc[1].id, position: 'after', text: 'MIDDLE' }] } as never);
    expect(r.success).toBe(false);
    expect(JSON.stringify(r.errors)).toMatch(/E_VALIDATION/);
    expect(JSON.stringify(r.errors)).toMatch(/table of contents/i);
    expect(t.xml()).not.toContain('MIDDLE');
  });

  it('a second table of contents anchored on an entry does not nest inside the first', async () => {
    const t = await withToc();
    const last = t.inToc[t.inToc.length - 1];
    const r: any = await t.engine.executeBatch({ operations: [{ action: 'field', operation: 'insertTOC', levels: 2, anchor: last.id, position: 'after' }] } as never);
    if (r.success) {
      const xml = t.xml();
      expect((xml.match(/<w:sdt>/g) ?? []).length).toBe(2);
      expect(xml.indexOf('<w:sdt>', xml.indexOf('<w:sdt>') + 1)).toBeGreaterThan(xml.indexOf('</w:sdt>'));
    } else {
      expect(JSON.stringify(r.errors)).toMatch(/E_VALIDATION/);
    }
  });

  it('deleting every paragraph of the table of contents leaves no empty control behind', async () => {
    const t = await withToc();
    const r: any = await t.engine.executeBatch({ operations: [{ action: 'delete', target: t.inToc.map((n) => n.id) }] } as never);
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    const xml = t.xml();
    expect(xml).not.toContain('<w:sdt>');
    expect(xml).not.toMatch(/<w:sdtContent\s*\/>/);
  });
});
