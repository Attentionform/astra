import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import {
  DocxParser,
  OperationEngine,
  ToonGenerator,
  convertAstToHtml,
  createBlankDocxBuffer,
  validateDocxBuffer,
} from '@attentionform/astra-engine';

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ' +
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';

function picDrawing(id: number, descr?: string): string {
  const descrAttr = descr !== undefined ? ` descr="${descr}"` : '';
  return `<w:r><w:drawing><wp:inline><wp:extent cx="9525" cy="9525"/>` +
    `<wp:docPr id="${id}" name="Picture ${id}"${descrAttr}/>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="p${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="rIdImg${id}"/></pic:blipFill></pic:pic>` +
    `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
}

function chartDrawing(id: number, descr?: string): string {
  const descrAttr = descr !== undefined ? ` descr="${descr}"` : '';
  return `<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/>` +
    `<wp:docPr id="${id}" name="Chart ${id}"${descrAttr}/>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">` +
    `<c:chart r:id="rIdChart${id}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
}

function shapeDrawing(id: number): string {
  return `<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/>` +
    `<wp:docPr id="${id}" name="Shape ${id}"/>` +
    `<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"/>` +
    `</a:graphic></wp:inline></w:drawing></w:r>`;
}

function docxWithTableXml(tblXml: string): Buffer {
  const zip = new AdmZip(createBlankDocxBuffer('blank'));
  let docXml = zip.readAsText('word/document.xml');
  const start = docXml.indexOf('<w:body>') + '<w:body>'.length;
  const end = docXml.lastIndexOf('<w:sectPr');
  docXml = docXml.slice(0, start) + tblXml + '<w:p/>' + docXml.slice(end);
  // Ensure namespaces used by drawing fragments exist on the document root if needed.
  if (!docXml.includes('xmlns:mc=')) {
    docXml = docXml.replace('<w:document ', '<w:document xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ');
  }
  zip.updateFile('word/document.xml', Buffer.from(docXml, 'utf8'));
  return zip.toBuffer();
}

function tableOf(html: string): string {
  const start = html.indexOf('<table');
  const end = html.indexOf('</table>', start);
  return start >= 0 && end >= 0 ? html.slice(start, end + '</table>'.length) : '';
}

function docPrNames(docXml: string): string[] {
  return [...docXml.matchAll(/<wp:docPr\b[^>]*\bname="([^"]*)"[^>]*\/>/g)].map((m) => m[1]);
}

const TINY_PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
  'base64',
);

const SIMPLE_CHART_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Cell &lt;Chart&gt; Title</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>
    <c:plotArea>
      <c:barChart>
        <c:barDir val="col"/><c:grouping val="clustered"/>
        <c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Rev</c:v></c:tx>
          <c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt></c:strLit></c:cat>
          <c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>25</c:v></c:pt></c:numLit></c:val>
        </c:ser>
      </c:barChart>
    </c:plotArea>
  </c:chart>
</c:chartSpace>`;

function docxWithMediaAndChartTable(
  tblXml: string,
  opts: { images?: Array<{ id: number; name: string }>; charts?: Array<{ id: number; name: string; xml: string }> } = {},
): Buffer {
  const zip = new AdmZip(docxWithTableXml(tblXml));
  let relsXml = zip.readAsText('word/_rels/document.xml.rels');
  const addedRels: string[] = [];
  for (const img of opts.images ?? []) {
    zip.addFile(`word/media/${img.name}`, TINY_PNG);
    addedRels.push(
      `<Relationship Id="rIdImg${img.id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${img.name}"/>`,
    );
  }
  for (const ch of opts.charts ?? []) {
    zip.addFile(`word/charts/${ch.name}`, Buffer.from(ch.xml, 'utf8'));
    addedRels.push(
      `<Relationship Id="rIdChart${ch.id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/${ch.name}"/>`,
    );
  }
  if (addedRels.length > 0) {
    relsXml = relsXml.replace('</Relationships>', `${addedRels.join('')}</Relationships>`);
    zip.updateFile('word/_rels/document.xml.rels', Buffer.from(relsXml, 'utf8'));
  }
  return zip.toBuffer();
}

describe('HTML export of pictures and charts in table cells', () => {
  it('draws embedded pictures as <img> and charts as <svg> in document order, escaping text and alt', async () => {
    const tbl = `<w:tbl ${NS}><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>` +
      `<w:tr><w:tc><w:p><w:r><w:t>Label &lt;x&gt;</w:t></w:r></w:p></w:tc>` +
      `<w:tc><w:p><w:r><w:t>Before</w:t></w:r>${picDrawing(1, 'Tiny &lt;dot&gt;')}<w:r><w:t>After</w:t></w:r></w:p></w:tc></w:tr>` +
      `<w:tr><w:tc><w:p><w:r><w:t>Metric</w:t></w:r></w:p></w:tc>` +
      `<w:tc><w:p><w:r><w:t>Lead</w:t></w:r>${chartDrawing(2, 'Revenue chart')}<w:r><w:t>Tail</w:t></w:r></w:p></w:tc></w:tr>` +
      `</w:tbl>`;
    const parser = new DocxParser(docxWithMediaAndChartTable(tbl, {
      images: [{ id: 1, name: 'tiny.png' }],
      charts: [{ id: 2, name: 'chart1.xml', xml: SIMPLE_CHART_XML }],
    }));
    const ast = await parser.getAST();
    const html = tableOf(convertAstToHtml(ast, 'T', parser));

    expect(html).toContain('Label &lt;x&gt;');
    expect(html).toContain('<img src="data:image/png;base64,');
    expect(html).toContain('alt="Tiny &lt;dot&gt;"');
    expect(html.indexOf('Before')).toBeLessThan(html.indexOf('<img '));
    expect(html.indexOf('<img ')).toBeLessThan(html.indexOf('After'));

    expect(html).toContain('<svg');
    expect(html).toContain('Cell &lt;Chart&gt; Title');
    expect(html).not.toContain('Cell <Chart> Title');
    expect(html.indexOf('Lead')).toBeLessThan(html.indexOf('<svg'));
    expect(html.indexOf('<svg')).toBeLessThan(html.indexOf('Tail'));

    expect(html).not.toContain('[Image:');
    expect(html).not.toContain('[Chart:');
  });

  it('draws <img> and <svg> in merged table cells and skips deleted/fallback drawings', async () => {
    const altContent =
      `<mc:AlternateContent><mc:Choice Requires="wps">${picDrawing(10, 'Choice pic')}</mc:Choice>` +
      `<mc:Fallback>${picDrawing(11, 'Fallback pic')}</mc:Fallback></mc:AlternateContent>`;
    const tbl = `<w:tbl ${NS}><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>` +
      `<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Header</w:t></w:r></w:p></w:tc></w:tr>` +
      `<w:tr><w:tc><w:p>${altContent}</w:p></w:tc>` +
      `<w:tc><w:p>${chartDrawing(12, 'Merged chart')}<w:del w:id="1" w:author="a">${picDrawing(13, 'Deleted pic')}</w:del></w:p></w:tc></w:tr>` +
      `</w:tbl>`;
    const parser = new DocxParser(docxWithMediaAndChartTable(tbl, {
      images: [
        { id: 10, name: 'choice.png' },
        { id: 11, name: 'fallback.png' },
        { id: 13, name: 'deleted.png' },
      ],
      charts: [{ id: 12, name: 'chart1.xml', xml: SIMPLE_CHART_XML }],
    }));
    const ast = await parser.getAST();
    const html = tableOf(convertAstToHtml(ast, 'T', parser));

    expect(html).toContain('alt="Choice pic"');
    expect(html.match(/<img /g)).toHaveLength(1);
    expect(html).not.toContain('Fallback pic');
    expect(html).not.toContain('Deleted pic');
    expect(html).toContain('<svg');
    expect(html).toContain('Cell &lt;Chart&gt; Title');
  });

  it('falls back to text markers only when image bytes or chart part cannot be resolved', async () => {
    const tbl = `<w:tbl ${NS}><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>` +
      `<w:tr><w:tc><w:p>${picDrawing(3)}</w:p></w:tc>` +
      `<w:tc><w:p>${chartDrawing(4, 'Missing &lt;Q1&gt;')}</w:p></w:tc></w:tr>` +
      `</w:tbl>`;
    const parser = new DocxParser(docxWithTableXml(tbl));
    const ast = await parser.getAST();
    const html = tableOf(convertAstToHtml(ast, 'T', parser));

    expect(html).toContain('[Image: Image]');
    expect(html).toContain('[Chart: Missing &lt;Q1&gt;]');
    expect(html).not.toContain('<img ');
    expect(html).not.toContain('<svg');
    expect(html).not.toContain('<Q1>');
  });
});

describe('inspect / TOON cell-level markers for pictures and charts', () => {
  it('shows [Image] and [Chart] in the cells that hold them and omits shapes, deleted and fallback drawings', async () => {
    const altContent =
      `<mc:AlternateContent><mc:Choice Requires="wps">${picDrawing(1, 'Tiny dot')}</mc:Choice>` +
      `<mc:Fallback>${picDrawing(2, 'Tiny dot')}</mc:Fallback></mc:AlternateContent>`;
    const tbl = `<w:tbl ${NS}><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>` +
      `<w:tr><w:tc><w:p><w:r><w:t>Label</w:t></w:r></w:p></w:tc>` +
      `<w:tc><w:p><w:r><w:t>PicCell</w:t></w:r>${altContent}</w:p></w:tc></w:tr>` +
      `<w:tr><w:tc><w:p><w:r><w:t>Metric</w:t></w:r></w:p></w:tc>` +
      `<w:tc><w:p>${chartDrawing(3, 'Revenue')}</w:p></w:tc></w:tr>` +
      `<w:tr><w:tc><w:p>${shapeDrawing(4)}</w:p></w:tc>` +
      `<w:tc><w:p><w:del w:id="1" w:author="a">${picDrawing(5, 'Gone')}</w:del></w:p></w:tc></w:tr>` +
      `</w:tbl>`;
    const parser = new DocxParser(docxWithTableXml(tbl));
    const ast = await parser.getAST();
    const toon = new ToonGenerator();
    for (const fidelity of ['standard', 'compact'] as const) {
      const table = toon.toon(ast, { fidelity });
      const row = table.rows.find((r) => r.flags.includes('[TBL]'));
      expect(row).toBeDefined();
      expect(row!.text).toContain('r1c2 PicCell [Image]');
      expect(row!.text.match(/\[Image\]/g)).toHaveLength(1);
      expect(row!.text).toContain('r2c2 [Chart]');
      expect(row!.text).not.toContain('r3c1 [Image]');
      expect(row!.text).not.toContain('r3c2 [Image]');
    }
  });
});

describe('chart wp:docPr name follows Word behavior', () => {
  it('uses Chart N on insert (not the title) for 2D and 3D charts and stays unchanged on title update', async () => {
    const parser = new DocxParser(createBlankDocxBuffer('blank'));
    const ast: any = await parser.getAST();
    const engine = new OperationEngine(ast, parser);
    const anchor = ast.sections[0].nodes[0].id as string;

    const inserted = await engine.executeBatch({
      operations: [
        {
          action: 'chart',
          operation: 'insert',
          anchor,
          id: 'c1',
          chartType: 'column',
          title: 'OldTitle',
          categories: ['Q1', 'Q2'],
          series: [{ name: 'A', values: [1, 2] }],
        },
        {
          action: 'chart',
          operation: 'insert',
          anchor,
          id: 'c2',
          chartType: 'bar3D',
          title: 'Old3D',
          categories: ['Q1', 'Q2'],
          series: [{ name: 'A', values: [3, 4] }],
        },
      ],
    } as any);
    expect(inserted.success).toBe(true);

    const beforeNames = docPrNames(new AdmZip(parser.rezip()).readAsText('word/document.xml'));
    expect(beforeNames).toEqual(['Chart 1', 'Chart 2']);

    const updated = await engine.executeBatch({
      operations: [
        { action: 'chart', operation: 'update', target: 'c1', title: 'NewTitle' },
      ],
    } as any);
    expect(updated.success).toBe(true);

    const zip = new AdmZip(parser.rezip());
    const afterNames = docPrNames(zip.readAsText('word/document.xml'));
    expect(afterNames).toEqual(['Chart 1', 'Chart 2']);
    expect(afterNames).not.toContain('OldTitle');
    expect(zip.readAsText('word/charts/chart1.xml')).toContain('<a:t>NewTitle</a:t>');

    const validation = await validateDocxBuffer(parser.rezip());
    expect(validation.errors).toEqual([]);
  });

  it('leaves a custom Word object name alone when the chart title changes', async () => {
    const parser = new DocxParser(createBlankDocxBuffer('blank'));
    const ast: any = await parser.getAST();
    const engine = new OperationEngine(ast, parser);
    const anchor = ast.sections[0].nodes[0].id as string;

    await engine.executeBatch({
      operations: [
        {
          action: 'chart',
          operation: 'insert',
          anchor,
          id: 'c1',
          chartType: 'column',
          title: 'Original',
          categories: ['Q1', 'Q2'],
          series: [{ name: 'A', values: [1, 2] }],
        },
      ],
    } as any);

    // Simulate a chart whose Selection Pane name was set in Word.
    const zip = new AdmZip(parser.rezip());
    const xml = zip.readAsText('word/document.xml').replace(/name="(?:Chart 1|Original)"/, 'name="Custom Object"');
    zip.updateFile('word/document.xml', Buffer.from(xml, 'utf8'));

    const reopened = new DocxParser(zip.toBuffer());
    const reopenedAst: any = await reopened.getAST();
    const reopenedEngine = new OperationEngine(reopenedAst, reopened);
    const chartNode = reopenedAst.sections[0].nodes.find((n: any) => n.type === 'chart');
    const res = await reopenedEngine.executeBatch({
      operations: [
        { action: 'chart', operation: 'update', target: chartNode.id, title: 'Renamed' },
      ],
    } as any);
    expect(res.success).toBe(true);
    expect(docPrNames(new AdmZip(reopened.rezip()).readAsText('word/document.xml'))).toEqual(['Custom Object']);
  });
});
