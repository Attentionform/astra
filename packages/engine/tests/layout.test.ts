/** Columns set with the section break, and what a printed paper lays out without text boxes. */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../src/index';

const sectionsOf = async (doc: Document): Promise<Array<{ columns: string; type: string | undefined }>> => {
  const xml = new AdmZip(await doc.toBuffer()).readAsText('word/document.xml');
  return (xml.match(/<w:sectPr[ >].*?<\/w:sectPr>/gs) ?? []).map((sect) => ({
    columns: /<w:cols[^>]* w:num="(\d+)"/.exec(sect)?.[1] ?? '1',
    type: /<w:type w:val="(\w+)"/.exec(sect)?.[1],
  }));
};

const para = (text: string) => ({ action: 'insert', type: 'paragraph', anchor: 'end', text }) as never;
const brk = (more: object) => ({ action: 'insert', type: 'sectionBreak', anchor: 'end', breakType: 'continuous', ...more }) as never;

describe('a section break that sets columns', () => {
  it('gives the text after it two columns and leaves the text before in one', async () => {
    const doc = await Document.create();
    await doc.batch([para('Title'), brk({ columns: 2, spacing: 360 }), para('Body')]);
    expect((await sectionsOf(doc)).map((s) => s.columns)).toEqual(['1', '2']);
    expect(new AdmZip(await doc.toBuffer()).readAsText('word/document.xml')).toContain('w:space="360"');
  });

  it('goes back to one column', async () => {
    const doc = await Document.create();
    await doc.batch([para('Title'), brk({ columns: 2 }), para('Body'), brk({ columns: 1 }), para('Wide')]);
    expect((await sectionsOf(doc)).map((s) => s.columns)).toEqual(['1', '2', '1']);
  });

  it('keeps the columns when none are given', async () => {
    const doc = await Document.create();
    await doc.batch([para('Title'), brk({ columns: 2 }), para('Body'), brk({}), para('More')]);
    expect((await sectionsOf(doc)).map((s) => s.columns)).toEqual(['1', '2', '2']);
  });

  it('works in the middle of the text', async () => {
    const doc = await Document.create();
    await doc.batch([{ ...(para('One') as object), id: 'a' } as never, para('Two')]);
    await doc.batch([{ action: 'insert', type: 'sectionBreak', anchor: 'a', position: 'after', breakType: 'continuous', columns: 2 } as never]);
    expect((await sectionsOf(doc)).map((s) => s.columns)).toEqual(['1', '2']);
  });

  it('refuses columns on another insert, and spacing alone', async () => {
    const doc = await Document.create();
    await expect(doc.batch([{ action: 'insert', type: 'paragraph', anchor: 'end', text: 'x', columns: 2 } as never])).rejects.toThrow(/has no columns/);
    await expect(doc.batch([brk({ spacing: 360 })])).rejects.toThrow(/no columns are given/);
  });
});

describe('pictures side by side, and links', () => {
  const xmlOf = async (doc: Document): Promise<string> => new AdmZip(await doc.toBuffer()).readAsText('word/document.xml');

  it('lays two pictures in a table without borders, names them in Markdown, and captions them as a figure', async () => {
    const doc = await Document.create();
    await doc.batch([
      { action: 'insert', type: 'table', anchor: 'end', id: 'g', rows: [['', ''], ['(a) First', '(b) Second']], borders: 'none' },
      { action: 'image', operation: 'insert', anchor: 'g:r1c1', sample: 'logo', width: '45%', altText: 'first panel' },
      { action: 'image', operation: 'insert', anchor: 'g:r1c2', sample: 'logo', width: '45%', altText: 'second panel' },
      { action: 'table', operation: 'setCaption', target: 'g', captionText: 'Figure 1: Two panels.', captionPosition: 'below', label: 'panels' },
    ] as never);
    const markdown = await doc.toMarkdown();
    expect(markdown).toContain('[Image: first panel]');
    expect(markdown).toContain('[Image: second panel]');
    expect(markdown).toContain('Figure 1: Two panels.');
    expect(await xmlOf(doc)).toContain('SEQ Figure');
    expect(await xmlOf(doc)).not.toContain('SEQ Table');
  });

  it('writes links without a line under them when the Hyperlink style has none', async () => {
    const doc = await Document.create();
    await doc.batch([{ action: 'namedStyle', operation: 'modify', styleName: 'Hyperlink', properties: { color: '000000', underline: false } } as never]);
    await doc.compose('See [the page](https://example.org).');
    const xml = await xmlOf(doc);
    expect(xml).toContain('<w:color w:val="000000"/>');
    expect(xml).toContain('<w:u w:val="none"/>');
  });
});

describe('underline', () => {
  it('draws a line when switched on, and says none when switched off', async () => {
    const doc = await Document.create();
    await doc.batch([
      { action: 'insert', type: 'paragraph', anchor: 'end', id: 'p', text: 'Underline this word.' },
      { action: 'style', target: 'p', match: 'word', underline: true },
    ] as never);
    const xmlOf = async (): Promise<string> => new AdmZip(await doc.toBuffer()).readAsText('word/document.xml');
    expect(await xmlOf()).toContain('<w:u w:val="single"/>');
    expect(await doc.toMarkdown()).toContain('<u>word</u>');
    await doc.batch([{ action: 'style', target: 'p', match: 'word', underline: false } as never]);
    expect(await xmlOf()).toContain('<w:u w:val="none"/>');
    expect(await doc.toMarkdown()).not.toContain('<u>');
  });
});

describe('a box in an export', () => {
  it('is not taken for a ruled line', async () => {
    const doc = await Document.create();
    const line = { style: 'single', sz: 6, color: '000000' };
    await doc.batch([
      { action: 'insert', type: 'paragraph', anchor: 'end', id: 'p', text: 'You are a helpful assistant.' },
      { action: 'style', target: 'p', borderBox: line },
    ] as never);
    expect(await doc.toMarkdown()).not.toContain('---');
    expect(await doc.toHtml()).not.toContain('<hr');
  });
});

describe('a picture in Markdown with a width', () => {
  const png = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEElEQVR4nGP8z8AARwzUcAAAyu0D/9wKjJsAAAAASUVORK5CYII=';
  const extent = async (markdown: string): Promise<string[]> => {
    const doc = await Document.create();
    await doc.compose(markdown);
    const xml = new AdmZip(await doc.toBuffer()).readAsText('word/document.xml');
    const [, cx, cy] = /<wp:extent cx="(\d+)" cy="(\d+)"/.exec(xml) ?? [];
    return [cx, cy];
  };

  it.each([
    [`![two](${png}){width=2in}\n`],
    [`![two](${png})\n{width=2in}\n`],
    [`![two](${png}){#fig:a width=2in}\n\nSee @fig:a.\n`],
    [`![Figure of [7] and [8].](${png}){#fig:a width=2in}\n`],
  ])('takes it, and keeps the shape of the picture', async (markdown) => {
    expect(await extent(markdown)).toEqual(['1828800', '914400']);
  });

  it('refuses what a picture does not take', async () => {
    const doc = await Document.create();
    await expect(doc.compose(`![two](${png}){width=2in height=1in}\n`)).rejects.toThrow(/not something a picture takes/);
  });
});

describe('captions', () => {
  const png = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEElEQVR4nGP8z8AARwzUcAAAyu0D/9wKjJsAAAAASUVORK5CYII=';
  const paragraphs = async (doc: Awaited<ReturnType<typeof Document.create>>): Promise<string[]> =>
    new AdmZip(await doc.toBuffer()).readAsText('word/document.xml').match(/<w:p[ >].*?<\/w:p>/gs) ?? [];
  const captionOf = (all: string[], word: string): string => all.find((p) => p.includes('w:val="Caption"') && p.includes(word))!;

  it('reads marks and formulas in the caption of a table and of a figure', async () => {
    const doc = await Document.create();
    await doc.compose(`![Rate \\(n^2\\) of *each* codec.](${png}){#fig:a}\n\nTable: Sizes \\(d_k\\) of *all* layers. {#tab:t}\n\n| a |\n|---|\n| 1 |\n`);
    const all = await paragraphs(doc);
    for (const caption of [captionOf(all, 'SEQ Figure'), captionOf(all, 'SEQ Table')]) {
      expect(caption).toContain('<m:oMath');
      expect(caption).toContain('<w:i/>');
      expect(caption).not.toContain('\\(');
      expect(caption.replace(/<w:instrText[^>]*>[^<]*<\/w:instrText>/g, '')).not.toContain('*');
    }
  });

  it('writes a formula set again in a caption, and keeps its number', async () => {
    const doc = await Document.create();
    await doc.compose('Table: Sizes. {#tab:t}\n\n| a |\n|---|\n| 1 |\n');
    await doc.batch([{ action: 'table', operation: 'setCaption', target: 'table:1', captionText: 'Table 1: Sizes \\(d_k\\).' }]);
    const caption = captionOf(await paragraphs(doc), 'SEQ Table');
    expect(caption).toContain('<m:oMath');
    expect(caption).toContain('w:name="_Ref_tab_t"');
    expect(caption).not.toContain('\\(');
    expect(await doc.toMarkdown()).toContain('Table 1: Sizes \\(d_k\\).');
  });

  it('keeps the lines of a caption on one page', async () => {
    const doc = await Document.create();
    const styles = new AdmZip(await doc.toBuffer()).readAsText('word/styles.xml');
    expect(/<w:style [^>]*w:styleId="Caption">.*?<\/w:style>/s.exec(styles)![0]).toContain('<w:keepLines/>');
  });

  it('keeps a picture with the caption below it, and lets go of what follows', async () => {
    const doc = await Document.create();
    await doc.compose(`![Figure 1: One.](${png}){#fig:a}\n\nAfter.\n`);
    const all = await paragraphs(doc);
    const picture = all.find((p) => p.includes('<w:drawing'))!;
    expect(picture).toContain('<w:keepNext/>');
    expect(captionOf(all, 'One.')).toContain('<w:keepNext w:val="0"/>');
  });
});

describe('pictures and a layout that changes within one batch', () => {
  const png = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEElEQVR4nGP8z8AARwzUcAAAyu0D/9wKjJsAAAAASUVORK5CYII=';
  const width = async (doc: Awaited<ReturnType<typeof Document.create>>): Promise<string> =>
    /<wp:extent cx="(\d+)"/.exec(new AdmZip(await doc.toBuffer()).readAsText('word/document.xml'))![1];
  const build = async (): Promise<{ doc: Awaited<ReturnType<typeof Document.create>>; picture: string; after: string }> => {
    const doc = await Document.create();
    await doc.batch([{ action: 'pageSetup', columns: 2 }]);
    await doc.compose(`Before.\n\n![wide](${png}){width=6in}\n\nAfter.\n`);
    const ids = (await doc.inspect()).split('\n').map((line) => line.split(' | ')).filter((cells) => /^\s*\d+\s*$/.test(cells[1] ?? '')).map((cells) => cells[0].trim());
    return { doc, picture: ids[1], after: ids[2] };
  };

  it('judges a picture by the columns it ends in, not by a step on the way', async () => {
    const { doc, picture, after } = await build();
    const result = await doc.batch([
      { action: 'insert', type: 'sectionBreak', anchor: picture, position: 'before', breakType: 'continuous', columns: 2 },
      { action: 'section', operation: 'setColumns', sectionIndex: 1, columns: 1 },
      { action: 'insert', type: 'sectionBreak', anchor: picture, position: 'before', breakType: 'continuous', columns: 1 },
      { action: 'insert', type: 'sectionBreak', anchor: after, position: 'before', breakType: 'continuous', columns: 2 },
    ]);
    expect(await width(doc)).toBe('5486400');
    expect((result.warnings ?? []).join(' ')).not.toContain('Resized');
  });

  it('still makes a picture fit the columns it is left in, and says so', async () => {
    const { doc } = await build();
    const result = await doc.batch([{ action: 'section', operation: 'setColumns', sectionIndex: 1, columns: 2 }]);
    expect(Number(await width(doc))).toBeLessThan(3000000);
    expect((result.warnings ?? []).join(' ')).toContain('to fit the column');
  });
});
