import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { Document, DocxParser, convertAstToHtml, createBlankDocxBuffer } from '../../packages/engine/src/index';

const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
const V = 'xmlns:v="urn:schemas-microsoft-com:vml"';
const WPS = 'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';

describe('a formula in a text box', () => {
  it('is read once, and the words after it stay whole', async () => {
    const box = '<w:txbxContent><w:p><w:r><w:t xml:space="preserve">box </w:t></w:r><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p></w:txbxContent>';
    const paragraph =
      `<w:p><w:r><w:t xml:space="preserve">before </w:t></w:r><w:r><mc:AlternateContent><mc:Choice Requires="wps">` +
      `<w:drawing><wps:wsp><wps:txbx>${box}</wps:txbx></wps:wsp></w:drawing></mc:Choice>` +
      `<mc:Fallback><w:pict><v:shape><v:textbox>${box}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>` +
      `<w:r><w:t>after</w:t></w:r></w:p>`;
    const zip = new AdmZip(createBlankDocxBuffer('blank'));
    const xml = zip.readAsText('word/document.xml');
    const body = xml.indexOf('<w:body>') + '<w:body>'.length;
    const namespaces = [M, MC, V, WPS].filter((ns) => !xml.includes(ns.split('=')[0]!)).join(' ');
    const written = (xml.slice(0, body) + paragraph + xml.slice(xml.lastIndexOf('<w:sectPr'))).replace('<w:document ', `<w:document ${namespaces} `);
    zip.updateFile('word/document.xml', Buffer.from(written, 'utf8'));
    const ast = await new DocxParser(zip.toBuffer()).getAST();
    expect(ast.sections[0]!.nodes[0]!.metadata.text).toBe('before box \\(x\\)after');
  });
});

describe('HTML export of a chart in a table cell', () => {
  it('finds a chart part named from the package root', async () => {
    const doc = await Document.create({ markdown: 'Intro.\n\n| a |\n|---|\n| b |\n' });
    const intro = doc.ast.sections[0]!.nodes[0]!.id;
    await doc.batch([{ action: 'chart', operation: 'insert', anchor: intro, chartType: 'column', title: 'Sales', categories: ['q1'], series: [{ name: 's', values: [1] }] }] as never);
    const zip = new AdmZip(await doc.toBuffer());
    const rels = zip.readAsText('word/_rels/document.xml.rels');
    expect(rels).toContain('Target="charts/');
    zip.updateFile('word/_rels/document.xml.rels', Buffer.from(rels.replace('Target="charts/', 'Target="/word/charts/'), 'utf8'));
    // The paragraph that holds the chart goes into the first cell.
    const xml = zip.readAsText('word/document.xml');
    const chart = /<w:p\b(?:(?!<\/w:p>).)*?<c:chart\b(?:(?!<\/w:p>).)*<\/w:p>/s.exec(xml)![0];
    const moved = xml.replace(chart, '').replace('</w:tc>', `${chart}</w:tc>`);
    zip.updateFile('word/document.xml', Buffer.from(moved, 'utf8'));
    const parser = new DocxParser(zip.toBuffer());
    const html = convertAstToHtml(await parser.getAST(), 'T', parser);
    expect(html).toContain('<svg');
    expect(html).not.toContain('[Chart:');
  });
});
