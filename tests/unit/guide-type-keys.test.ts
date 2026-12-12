/**
 * The type keys of a style guide (A19, UI-3): Body Size, Line Spacing, Heading 3, Title and Link. Each one is read, checked for contrast
 * where it is a text colour, and reaches the styles of a new document; the heading and title keys also reach a document that exists.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser } from '../../packages/engine/src/parser';
import { parseStyleGuide } from '../../packages/engine/src/style-guide/parser';
import { OperationEngine } from '../../packages/engine/src/operation-engine';

const guide = (body: string) => parseStyleGuide(`# Style Guide: T\n\n${body}\n`);

const stylesOf = (parser: DocxParser): string => new AdmZip(parser.rezip()).readAsText('word/styles.xml');

/** The XML of one style, or of the document defaults. */
function style(xml: string, id: string): string {
  if (id === 'defaults') return /<w:docDefaults>.*?<\/w:docDefaults>/s.exec(xml)![0];
  const found = xml.split('<w:style ').find((part) => part.includes(`w:styleId="${id}"`));
  return found!.split('</w:style>')[0]!;
}

const sizeOf = (xml: string): number => Number(/<w:sz w:val="(\d+)"/.exec(xml)?.[1]);

const fromGuide = (body: string, template = 'report') => {
  const read = guide(body);
  const parser = DocxParser.createNewDocument(template, { guide: read.config });
  return { read, parser, styles: stylesOf(parser) };
};

describe('type keys of a style guide', () => {
  it('reads each key, with no warning', () => {
    const read = guide('## Typography\n- Body Size: 12pt\n- Line Spacing: 1.15\n- Heading 3: #334455, bold, 13pt\n- Title: #112233, Georgia, 32pt\n\n## Palette\n- Link: #0055AA');
    expect(read.warnings).toEqual([]);
    expect(read.config.typography.bodySizePt).toBe(12);
    expect(read.config.typography.lineSpacing).toBe(1.15);
    expect(read.config.typography.heading3).toEqual({ color: '334455', bold: true, sizePt: 13 });
    expect(read.config.typography.title).toEqual({ color: '112233', font: 'Georgia', sizePt: 32 });
    expect(read.config.palette.link).toBe('0055AA');
  });

  it('says what a wrong value is, and keeps the look of the template', () => {
    const read = guide('## Typography\n- Body Size: huge\n- Line Spacing: 9\n- Heading 3: blue-ish');
    expect(read.warnings).toHaveLength(3);
    expect(read.warnings.join('\n')).toMatch(/Body Size.*7 to 18/i);
    expect(read.warnings.join('\n')).toMatch(/Line Spacing.*1 to 3/i);
    expect(read.config.typography.bodySizePt).toBeUndefined();
    expect(read.config.typography.lineSpacing).toBeUndefined();
    expect(read.config.typography.heading3).toBeUndefined();
  });

  it('Body Size sets the body and scales the heading sizes with it', () => {
    const plain = stylesOf(DocxParser.createNewDocument('report'));
    const { styles } = fromGuide('## Typography\n- Body Size: 12pt');
    expect(sizeOf(style(styles, 'defaults'))).toBe(24);
    for (const id of ['Title', 'Heading1', 'Heading2', 'Heading3']) {
      expect(sizeOf(style(styles, id)), id).toBe(Math.round((sizeOf(style(plain, id)) * 24) / 22));
    }
  });

  it('a size in a heading or title key wins over the scale', () => {
    const { styles } = fromGuide('## Typography\n- Body Size: 12pt\n- Heading 1: 20pt\n- Title: 30pt');
    expect(sizeOf(style(styles, 'Heading1'))).toBe(40);
    expect(sizeOf(style(styles, 'Title'))).toBe(60);
  });

  it('Line Spacing sets the spacing of running text, not of headings', () => {
    const { styles } = fromGuide('## Typography\n- Line Spacing: 1.5');
    expect(style(styles, 'defaults')).toContain('w:line="360"');
    expect(style(styles, 'BodyText')).toContain('w:line="360"');
    expect(style(styles, 'Heading1')).toContain('w:line="240"');
  });

  it('Heading 1 to 3 and Title reach a new document', () => {
    const { styles } = fromGuide('## Palette\n- Primary: #1E3A8A\n\n## Typography\n- Heading 1: #7A0000\n- Heading 3: #005500, not bold\n- Title: #220044, Georgia');
    expect(style(styles, 'Heading1')).toContain('w:val="7A0000"');
    expect(style(styles, 'Heading1')).toContain('<w:b/>');
    expect(style(styles, 'Heading3')).toContain('w:val="005500"');
    expect(style(styles, 'Heading3')).not.toContain('<w:b/>');
    expect(style(styles, 'Title')).toContain('w:val="220044"');
    expect(style(styles, 'Title')).toContain('w:ascii="Georgia"');
  });

  it('Title falls back to Heading Font, then Primary', () => {
    const { styles } = fromGuide('## Palette\n- Primary: #1E3A8A\n\n## Typography\n- Heading Font: Georgia');
    expect(style(styles, 'Title')).toContain('w:val="1E3A8A"');
    expect(style(styles, 'Title')).toContain('w:ascii="Georgia"');
  });

  it('Link colours links, and Primary does when there is no Link', () => {
    expect(style(fromGuide('## Palette\n- Primary: #1E3A8A\n- Link: #005F5F').styles, 'Hyperlink')).toContain('w:val="005F5F"');
    expect(style(fromGuide('## Palette\n- Primary: #1E3A8A').styles, 'Hyperlink')).toContain('w:val="1E3A8A"');
  });

  it('darkens a text colour that cannot be read, and says so', () => {
    const { parser, styles } = fromGuide('## Palette\n- Link: #99DDFF\n\n## Typography\n- Heading 3: #FFEE88\n- Title: #EEEEEE');
    expect(parser.newDocumentWarnings.join('\n')).toMatch(/Link #99DDFF/);
    expect(parser.newDocumentWarnings.join('\n')).toMatch(/Heading 3 #FFEE88/);
    expect(parser.newDocumentWarnings.join('\n')).toMatch(/Title #EEEEEE/);
    for (const id of ['Hyperlink', 'Heading3', 'Title']) expect(style(styles, id)).not.toMatch(/99DDFF|FFEE88|EEEEEE/);
  });

  it('Heading 3 and Title reach a document that exists, when one is inserted', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const ast = await parser.getAST();
    const engine = new OperationEngine(ast, parser, { styleGuide: guide('## Typography\n- Heading 3: #005500, 15pt\n- Title: #220044').config });
    const result = await engine.executeBatch({
      operations: [
        { action: 'insert', anchor: 'end', content: { type: 'paragraph', text: 'Sub', style: 'Heading3' } },
        { action: 'insert', anchor: 'end', content: { type: 'paragraph', text: 'Name', style: 'Title' } },
      ],
    } as never);
    expect(result.success).toBe(true);
    const styles = stylesOf(parser);
    expect(style(styles, 'Heading3')).toContain('w:val="005500"');
    expect(sizeOf(style(styles, 'Heading3'))).toBe(30);
    expect(style(styles, 'Title')).toContain('w:val="220044"');
  });
});
