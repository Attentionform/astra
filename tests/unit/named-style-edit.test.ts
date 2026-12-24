/**
 * C20: `namedStyle` makes and changes styles. A company look is a set of styles that paragraphs and words then name, so a document is
 * restyled in one place. `create` makes a paragraph or a character style; `modify` changes one the sheet has, a built-in one too.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document, validateDocxBuffer } from '../../packages/engine/src/index';
import { inEveryLayer } from '../helpers/layers';
import { told } from '../helpers/advice';

/** The message of the error that a batch throws, or '' when it runs. */
const refusal = async (doc: Document, operations: unknown[]): Promise<string> => {
  try {
    await doc.batch(operations as never);
    return '';
  } catch (error) {
    return told(error);
  }
};
const stylesOf = async (doc: Document): Promise<string> => new AdmZip(await doc.toBuffer()).readAsText('word/styles.xml');
const styleBlock = (xml: string, id: string): string => new RegExp(`<w:style [^>]*w:styleId="${id}"[^]*?</w:style>`).exec(xml)?.[0] ?? '';

describe('namedStyle create', () => {
  it('makes a paragraph style with its formatting, in the order Word reads, and a paragraph takes it', async () => {
    const doc = await Document.create();
    await doc.batch([
      {
        action: 'namedStyle', operation: 'create', styleName: 'Pull Quote', basedOn: 'Normal',
        properties: { italic: true, color: '#7A1F3D', fontSize: '14pt', fontFamily: 'Georgia', alignment: 'center', spacingBefore: '12pt', spacingAfter: '12pt', indentLeft: '36pt', indentRight: '36pt', borderLeft: { style: 'single', sz: 18, color: '7A1F3D' }, keepWithNext: true },
      },
      { action: 'insert', type: 'paragraph', id: 'q', anchor: 'end', text: 'Less is more.' },
      { action: 'namedStyle', operation: 'apply', styleName: 'Pull Quote', target: 'q' },
    ] as never);
    const block = styleBlock(await stylesOf(doc), 'PullQuote');
    expect(block).toContain('w:type="paragraph"');
    expect(block).toContain('w:customStyle="1"');
    expect(block).toContain('<w:name w:val="Pull Quote"/>');
    expect(block).toContain('<w:basedOn w:val="Normal"/>');
    expect(block).toContain('<w:qFormat/>');
    // Children in the order of the schema: name, basedOn, qFormat, pPr, rPr.
    const order = ['w:name', 'w:basedOn', 'w:qFormat', 'w:pPr', 'w:rPr'].map((tag) => block.indexOf(`<${tag}`));
    expect(order.every((at) => at >= 0)).toBe(true);
    expect(order).toEqual([...order].sort((a, b) => a - b));
    expect(block).toMatch(/<w:ind [^>]*w:left="720"/);
    expect(block).toMatch(/<w:jc w:val="center"/);
    expect(block).toMatch(/<w:color w:val="7A1F3D"/);
    expect(block).toMatch(/<w:sz w:val="28"/);
    expect(block).toMatch(/<w:rFonts [^>]*w:ascii="Georgia"/);
    expect(block).toContain('<w:keepNext/>');
    const para = new AdmZip(await doc.toBuffer()).readAsText('word/document.xml');
    expect(para).toMatch(/<w:pStyle w:val="PullQuote"\/>[^]*?Less is more\./);
    expect((await validateDocxBuffer(await doc.toBuffer())).ok).toBe(true);
  });

  it('makes a character style, and words of a paragraph take it', async () => {
    const doc = await Document.create();
    await doc.batch([
      { action: 'namedStyle', operation: 'create', styleName: 'Brand Name', kind: 'character', properties: { bold: true, color: '1F3D7A', caps: true, letterSpacing: '1pt' } },
      { action: 'insert', type: 'paragraph', id: 'p', anchor: 'end', text: 'Made by Acme Ltd today.' },
      { action: 'namedStyle', operation: 'apply', styleName: 'Brand Name', target: 'p', match: 'Acme' },
    ] as never);
    const block = styleBlock(await stylesOf(doc), 'BrandName');
    expect(block).toContain('w:type="character"');
    expect(block).toContain('<w:basedOn w:val="DefaultParagraphFont"/>');
    expect(block).not.toContain('<w:pPr');
    expect(block).toMatch(/<w:b\/>/);
    expect(block).toMatch(/<w:caps\/>/);
    expect(new AdmZip(await doc.toBuffer()).readAsText('word/document.xml')).toMatch(/<w:rStyle w:val="BrandName"\/>[^]*?<w:t[^>]*>Acme<\/w:t>/);
    expect((await validateDocxBuffer(await doc.toBuffer())).ok).toBe(true);
  });

  it('builds on another style, and names the style that follows', async () => {
    const doc = await Document.create();
    await doc.batch([
      { action: 'namedStyle', operation: 'create', styleName: 'Chapter Opener', basedOn: 'Heading 1', next: 'Normal', properties: { pageBreakBefore: true, spacingAfter: '24pt' } },
    ] as never);
    const block = styleBlock(await stylesOf(doc), 'ChapterOpener');
    expect(block).toContain('<w:basedOn w:val="Heading1"/>');
    expect(block).toContain('<w:next w:val="Normal"/>');
    expect(block.indexOf('<w:basedOn')).toBeLessThan(block.indexOf('<w:next'));
    expect(block).toContain('<w:pageBreakBefore/>');
  });

  it.each([
    ['a name that is taken', { styleName: 'Heading 1' }, /already has a style named "Heading 1".*namedStyle modify/s],
    ['a name that cannot be an id', { styleName: '1st' }, /cannot name a style/],
    ['a style that is not there to build on', { styleName: 'Fresh', basedOn: 'Nope' }, /basedOn "Nope" is not a paragraph style.*Normal/s],
    ['a next style that is a character style', { styleName: 'Fresh', next: 'Strong' }, /next "Strong" is not a paragraph style/],
    ['paragraph keys on a character style', { styleName: 'Fresh', kind: 'character', properties: { alignment: 'center' } }, /character style formats words.*"alignment"/s],
    ['an indent that follows the page', { styleName: 'Fresh', properties: { indentLeft: '10%' } }, /depends on the page, and a style has none/],
    ['a colour that is not one', { styleName: 'Fresh', properties: { color: 'sparkly' } }, /colour|color/i],
  ])('refuses %s, and leaves the sheet as it was', async (_name, fields, message) => {
    const doc = await Document.create();
    const before = await stylesOf(doc);
    expect(await refusal(doc, [{ action: 'namedStyle', operation: 'create', ...fields }])).toMatch(message);
    expect(await stylesOf(doc)).toBe(before);
  });

  it('refuses a target, a match, and a key that is not a style key', async () => {
    const doc = await Document.create();
    for (const extra of [{ target: 'p1' }, { match: 'x' }, { properties: { placeholder: true } }, { properties: { match: 'x' } }]) {
      expect(await refusal(doc, [{ action: 'namedStyle', operation: 'create', styleName: 'Another', properties: { bold: true }, ...extra }]), JSON.stringify(extra)).not.toBe('');
    }
    expect(await stylesOf(doc)).not.toContain('"Another"');
  });
});

describe('namedStyle modify', () => {
  it('changes the formatting of a style the sheet has, and every paragraph in it follows', async () => {
    const doc = await Document.create();
    await doc.batch([
      { action: 'insert', type: 'paragraph', id: 'h', anchor: 'end', text: 'Title of it' },
      { action: 'namedStyle', operation: 'apply', styleName: 'Heading 1', target: 'h' },
      { action: 'namedStyle', operation: 'modify', styleName: 'Heading 1', properties: { color: '#112233', fontSize: '20pt', spacingAfter: '18pt', fontFamily: 'Georgia' } },
    ] as never);
    const block = styleBlock(await stylesOf(doc), 'Heading1');
    expect(block).toMatch(/<w:color w:val="112233"/);
    expect(block).toMatch(/<w:sz w:val="40"/);
    expect(block).toMatch(/<w:spacing [^>]*w:after="360"/);
    expect(block).toMatch(/<w:rFonts [^>]*w:ascii="Georgia"/);
    // The paragraph itself carries no direct formatting: the style does the work.
    expect(new AdmZip(await doc.toBuffer()).readAsText('word/document.xml')).not.toMatch(/Title of it[^]*<w:color/);
    expect((await validateDocxBuffer(await doc.toBuffer())).ok).toBe(true);
  });

  it('changes what a style is based on and what follows it, and refuses a loop', async () => {
    const doc = await Document.create();
    await doc.batch([
      { action: 'namedStyle', operation: 'create', styleName: 'Base One', properties: { bold: true } },
      { action: 'namedStyle', operation: 'create', styleName: 'Base Two', basedOn: 'Base One', next: 'Base One' },
      { action: 'namedStyle', operation: 'modify', styleName: 'Base Two', basedOn: 'Heading 2', next: 'Normal' },
    ] as never);
    const block = styleBlock(await stylesOf(doc), 'BaseTwo');
    expect(block).toContain('<w:basedOn w:val="Heading2"/>');
    expect(block).toContain('<w:next w:val="Normal"/>');
    expect(await refusal(doc, [{ action: 'namedStyle', operation: 'modify', styleName: 'Base One', basedOn: 'Base One' }])).toMatch(/built on it/);
    await doc.batch([{ action: 'namedStyle', operation: 'create', styleName: 'Base Three', basedOn: 'Base Two' }] as never);
    expect(await refusal(doc, [{ action: 'namedStyle', operation: 'modify', styleName: 'Base Two', basedOn: 'Base Three' }])).toMatch(/built on it/);
  });

  it.each([
    ['a style that is not in the sheet', { styleName: 'Nothing Like It', properties: { bold: true } }, /has no style named "Nothing Like It"/],
    ['nothing to change', { styleName: 'Heading 1' }, /sets nothing/],
    ['a kind that does not match', { styleName: 'Heading 1', kind: 'character', properties: { bold: true } }, /is a paragraph style, not a character style/],
  ])('refuses %s', async (_name, fields, message) => {
    const doc = await Document.create();
    expect(await refusal(doc, [{ action: 'namedStyle', operation: 'modify', ...fields }])).toMatch(message);
  });

  it('changes a table style too', async () => {
    const doc = await Document.create();
    await doc.batch([{ action: 'namedStyle', operation: 'modify', styleName: 'Table Grid', properties: { bold: true } }]);
    const styles = new AdmZip(await doc.toBuffer()).readAsText('word/styles.xml');
    expect(styles.match(/<w:style [^>]*w:styleId="TableGrid"[\s\S]*?<\/w:style>/)![0]).toContain('<w:b/>');
  });

  it('removes a paragraph flag with null and a border with its own style', async () => {
    const doc = await Document.create();
    await doc.batch([
      { action: 'namedStyle', operation: 'create', styleName: 'Boxed', properties: { keepWithNext: true, borderBottom: { style: 'single', sz: 8, color: 'AAAAAA' } } },
      { action: 'namedStyle', operation: 'modify', styleName: 'Boxed', properties: { keepWithNext: null } },
    ] as never);
    const block = styleBlock(await stylesOf(doc), 'Boxed');
    expect(block).not.toContain('<w:keepNext');
    expect(block).toContain('<w:pBdr>');
  });
});

describe('namedStyle apply is unchanged, and keeps its own arguments', () => {
  it('refuses the arguments of create and modify', async () => {
    const doc = await Document.create();
    expect(await refusal(doc, [
      { action: 'insert', type: 'paragraph', id: 'p', anchor: 'end', text: 'x' },
      { action: 'namedStyle', operation: 'apply', styleName: 'Heading 1', target: 'p', properties: { bold: true } },
    ])).toMatch(/does not take properties/);
  });
});

describe('named styles in every layer', () => {
  it('the same operations give the same style sheet and the same body', async () => {
    const operations = [
      { action: 'namedStyle', operation: 'create', styleName: 'Pull Quote', basedOn: 'Normal', properties: { italic: true, color: '7A1F3D', fontSize: '14pt', alignment: 'center', spacingBefore: '12pt', indentLeft: '36pt', borderLeft: { style: 'single', sz: 18, color: '7A1F3D' } } },
      { action: 'namedStyle', operation: 'create', styleName: 'Brand Name', kind: 'character', properties: { bold: true, color: '1F3D7A' } },
      { action: 'namedStyle', operation: 'modify', styleName: 'Heading 1', properties: { color: '112233' } },
      { action: 'insert', type: 'paragraph', id: 'q', anchor: 'end', text: 'Acme says less is more.' },
      { action: 'namedStyle', operation: 'apply', styleName: 'Pull Quote', target: 'q' },
      { action: 'namedStyle', operation: 'apply', styleName: 'Brand Name', target: 'q', match: 'Acme' },
    ];
    const sheet = await inEveryLayer(operations, 'word/styles.xml');
    expect(sheet.cli).toContain('w:styleId="PullQuote"');
    expect(sheet.mcp).toEqual(sheet.cli);
    expect(sheet.toolkit).toEqual(sheet.cli);
    expect(sheet.document).toEqual(sheet.cli);
    const body = await inEveryLayer(operations);
    expect(body.cli).toContain('w:val="PullQuote"');
    expect(body.mcp).toEqual(body.cli);
    expect(body.toolkit).toEqual(body.cli);
    expect(body.document).toEqual(body.cli);
  });
});
