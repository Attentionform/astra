/** A style guide wins for every key it sets when the new document is made from a Word file (W10). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser } from '../../packages/engine/src/parser';
import { parseStyleGuide } from '../../packages/engine/src/style-guide/parser';
import { Document } from '../../packages/engine/src/api/document';
import * as fs from 'node:fs';
import * as os from 'node:os';
import * as path from 'node:path';

const GUIDE = parseStyleGuide(
  '# Brand\n\n## Typography\n- Font Family: Georgia\n- Heading Font: Verdana\n- Code Font: Consolas\n- Body Size: 12pt\n- Line Spacing: 1.5\n\n' +
    '## Palette\n- Primary: #7A1F1F\n- Neutral Dark: #222222\n\n## Layout\n- Margin: 0.5in\n- Page Size: A4\n\n## Footer\n- Center: Page {page}\n',
).config;

const company = () => Buffer.from(DocxParser.createNewDocument('report').rezip());
const partsOf = (parser: DocxParser) => {
  const zip = new AdmZip(parser.rezip());
  return { styles: zip.readAsText('word/styles.xml'), body: zip.readAsText('word/document.xml'), names: zip.getEntries().map((e) => e.entryName), zip };
};
const style = (xml: string, id: string): string => new RegExp(`<w:style [^>]*w:styleId="${id}"[^>]*>.*?</w:style>`, 's').exec(xml)![0];

describe('a guide on a Word file used as a template', () => {
  it('changes the fonts, sizes, colours, spacing, page and footer, and says so', () => {
    const parser = DocxParser.createFromTemplateFile(company(), { guide: GUIDE });
    const { styles, body, zip, names } = partsOf(parser);
    expect(style(styles, 'Normal')).toContain('w:ascii="Georgia"');
    expect(style(styles, 'Normal')).toContain('<w:sz w:val="24"/>');
    expect(style(styles, 'Normal')).toContain('w:line="360"');
    expect(style(styles, 'Heading1')).toContain('w:ascii="Verdana"');
    expect(style(styles, 'Heading1')).toContain('<w:color w:val="7A1F1F"/>');
    expect(style(styles, 'Title')).toContain('<w:color w:val="7A1F1F"/>');
    expect(style(styles, 'CodeChar')).toContain('w:ascii="Consolas"');
    expect(style(styles, 'Hyperlink')).toContain('<w:color w:val="7A1F1F"/>');
    expect(style(styles, 'Quote')).toContain('7A1F1F');
    expect(styles).not.toContain('1F3A5F');
    expect(body).toContain('w:w="11906"');
    expect(body).toContain('w:left="720"');
    expect(names.filter((n) => n.startsWith('word/footer')).some((n) => zip.readAsText(n).includes('PAGE'))).toBe(true);
    const said = parser.newDocumentWarnings.join('\n');
    expect(said).toMatch(/changed these parts of the template: body text \(.*font.*\), .*Heading 1 \(.*\), .*page, footer/);
  });

  it('leaves the file as it is without a guide, and with the guide that sets nothing', () => {
    const plain = partsOf(DocxParser.createFromTemplateFile(company())).styles;
    const nothing = DocxParser.createFromTemplateFile(company(), { guide: parseStyleGuide('# Empty\n').config });
    expect(partsOf(nothing).styles).toBe(plain);
    expect(nothing.newDocumentWarnings.join(' ')).toContain('sets nothing');
  });

  it('a page or margins of the caller win over the guide', () => {
    const { body } = partsOf(DocxParser.createFromTemplateFile(company(), { guide: GUIDE, page: { size: 'Letter' } }));
    expect(body).toContain('w:w="12240"');
    expect(body).toContain('w:left="720"');
  });

  it('gives a valid document', async () => {
    const parser = DocxParser.createFromTemplateFile(company(), { guide: GUIDE });
    expect((await parser.validateOOXML({})).errors).toEqual([]);
  });

  it('works from Document.create', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-tpl-guide-'));
    try {
      const file = path.join(dir, 'company.docx');
      fs.writeFileSync(file, company());
      const document = await Document.create({ template: file, compose: { styleGuide: GUIDE } });
      expect(document.createWarnings.join(' ')).toContain('changed these parts of the template');
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  });
});

describe('a guide font on a style that takes its fonts from the theme', () => {
  it("keeps the theme's East Asian font, which a Latin font cannot replace", () => {
    const file = fs.readFileSync(path.resolve(__dirname, '../fixtures/sections/python-docx-three-sections.docx'));
    const { styles } = partsOf(DocxParser.createFromTemplateFile(file, { guide: GUIDE }));
    const fonts = /<w:rFonts[^>]*>/.exec(style(styles, 'Heading1'))![0];
    expect(fonts).toContain('w:ascii="Verdana"');
    expect(fonts).toContain('w:eastAsiaTheme="majorEastAsia"');
    expect(fonts).not.toContain('w:asciiTheme');
  });
});
