/** The Markdown that people and models write composes: nested lists, H4 to H6, task lists and four inline tags (U6, UX-6). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser } from '../../packages/engine/src/parser';
import { composeDocument } from '../../packages/engine/src/compose/markdown';

async function compose(markdown: string) {
  const parser = DocxParser.createNewDocument('blank');
  const result = await composeDocument(parser, markdown);
  expect(result.errors).toEqual([]);
  const zip = new AdmZip(parser.rezip());
  const xml = zip.readAsText('word/document.xml');
  const paragraphs = [...xml.matchAll(/<w:p[ >].*?<\/w:p>/gs)].map((m) => {
    const p = m[0];
    return {
      xml: p,
      text: [...p.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((t) => t[1]).join(''),
      style: /<w:pStyle w:val="([^"]+)"/.exec(p)?.[1],
      num: /<w:numId w:val="(\d+)"/.exec(p)?.[1],
      level: /<w:ilvl w:val="(\d+)"/.exec(p)?.[1],
      left: /<w:ind [^>]*w:left="(\d+)"/.exec(p)?.[1],
    };
  });
  return { parser, paragraphs, xml, numbering: zip.readAsText('word/numbering.xml'), styles: zip.readAsText('word/styles.xml') };
}
const errorOf = async (markdown: string) => {
  try {
    const result = await composeDocument(DocxParser.createNewDocument('blank'), markdown);
    return result.errors.map((e) => e.error).join(' ');
  } catch (err) {
    return (err as Error).message;
  }
};
const valid = async (parser: DocxParser) => expect((await parser.validateOOXML({})).errors).toEqual([]);

describe('nested lists', () => {
  it('are levels of the list, and a numbered list inside a bullet list starts at 1', async () => {
    const { paragraphs, parser } = await compose('- a\n  - b\n    - c\n- d\n  1. e\n  2. f\n');
    expect(paragraphs.filter((p) => p.num).map((p) => [p.text, p.level])).toEqual([['a', '0'], ['b', '1'], ['c', '2'], ['d', '0'], ['e', '1'], ['f', '1']]);
    const [a, , , d, e, f] = paragraphs.filter((p) => p.num);
    expect(d.num).toBe(a.num);
    expect(e.num).not.toBe(a.num);
    expect(f.num).toBe(e.num);
    await valid(parser);
  });

  it('a second numbered list starts again, and a list keeps the number it starts with', async () => {
    const { paragraphs, numbering } = await compose('1. a\n2. b\n\ntext\n\n1. c\n\ntext\n\n4. d\n5. e\n');
    const [a, b, c, d, e] = paragraphs.filter((p) => p.num);
    expect([a.num, c.num, d.num]).toHaveLength(new Set([a.num, c.num, d.num]).size);
    expect([b.num, e.num]).toEqual([a.num, d.num]);
    const num = new RegExp(`<w:num w:numId="${d.num}"[ >].*?</w:num>`, 's').exec(numbering)![0];
    expect(num).toContain('<w:lvlOverride w:ilvl="0"><w:startOverride w:val="4"/></w:lvlOverride>');
  });

  it('keeps the second paragraph of an item, indented under it without a marker', async () => {
    const { paragraphs } = await compose('- a\n\n  second para\n- b\n');
    const second = paragraphs.find((p) => p.text === 'second para')!;
    expect(second.num).toBeUndefined();
    expect(second.left).toBe('720');
  });

  it('keeps a code block in an item', async () => {
    const { paragraphs } = await compose('1. run\n\n   ```sh\n   make\n   ```\n2. done\n');
    expect(paragraphs.find((p) => p.text === 'make')).toBeDefined();
    const [run, done] = paragraphs.filter((p) => p.num);
    expect(done.num).toBe(run.num);
  });
});

describe('task lists', () => {
  it('are check boxes that Word can tick', async () => {
    const { paragraphs, parser, xml } = await compose('- [ ] open\n- [x] closed\n  - [ ] under\n- plain\n');
    expect(xml.match(/<w14:checkbox>/g)).toHaveLength(3);
    expect(paragraphs.map((p) => p.text).filter(Boolean)).toEqual(['☐open', '☒closed', '☐under', 'plain']);
    expect(xml).toContain('<w14:checked w14:val="1"/>');
    expect(paragraphs.find((p) => p.text.endsWith('under'))!.left).toBe('1440');
    expect(paragraphs.filter((p) => p.num).map((p) => p.text)).toEqual(['plain']);
    await valid(parser);
  });

  it('keep the box when the text has bold in it', async () => {
    const { xml } = await compose('- [ ] pay the **rent**\n');
    expect(xml).toContain('<w14:checkbox>');
    expect(xml).toContain('<w:b/>');
  });
});

describe('headings below the third level', () => {
  it('are Heading 4 to 6, with styles the document has', async () => {
    const { paragraphs, styles, parser } = await compose('#### four\n\n##### five\n\n###### six\n');
    expect(paragraphs.map((p) => p.style).filter(Boolean)).toEqual(['Heading4', 'Heading5', 'Heading6']);
    for (const id of ['Heading4', 'Heading5', 'Heading6']) expect(styles).toContain(`w:styleId="${id}"`);
    await valid(parser);
  });

  it('are added to a document that does not define them', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const stylesDom = parser.getStylesDom()!;
    for (const style of Array.from(stylesDom.getElementsByTagName('w:style'))) {
      if (/^Heading/.test(style.getAttribute('w:styleId') ?? '')) style.parentNode!.removeChild(style);
    }
    expect((await composeDocument(parser, '## two\n\n##### five\n')).errors).toEqual([]);
    const styles = new AdmZip(parser.rezip()).readAsText('word/styles.xml');
    expect(styles).toMatch(/w:styleId="Heading5".*?<w:name w:val="heading 5"\/>.*?<w:outlineLvl w:val="4"\/>/s);
    expect(styles).toContain('w:styleId="Heading2"');
    await valid(parser);
  });
});

describe('the four inline tags', () => {
  it('break the line, lower, raise and underline', async () => {
    const { xml, parser } = await compose('one<br>two H<sub>2</sub>O x<sup>2</sup> <u>marked</u>\n');
    expect(xml).toContain('<w:br/>');
    expect(xml).toContain('<w:vertAlign w:val="subscript"/>');
    expect(xml).toContain('<w:vertAlign w:val="superscript"/>');
    expect(xml).toContain('<w:u w:val="single"/>');
    expect(xml).not.toContain('&lt;');
    await valid(parser);
  });

  it('work in lists, headings, quotes and table cells', async () => {
    const { xml } = await compose('## CO<sub>2</sub>\n\n- a<br/>b\n\n> <u>q</u>\n\n| h |\n|---|\n| x<sup>2</sup><br />y |\n');
    expect(xml.match(/<w:br\/>/g)).toHaveLength(2);
    expect(xml.match(/<w:vertAlign /g)).toHaveLength(2);
    expect(xml).not.toContain('&lt;');
  });

  it('other HTML, and a tag that is not closed, are refused with the line', async () => {
    expect(await errorOf('a\n\n<span>b</span>\n')).toMatch(/line 3.*HTML/i);
    expect(await errorOf('a <u>b\n')).toMatch(/line 1.*<u>/);
    expect(await errorOf('a </sub> b\n')).toMatch(/line 1.*<\/sub>/);
    expect(await errorOf('- x <em>y</em>\n')).toMatch(/line 1.*HTML/i);
  });
});
