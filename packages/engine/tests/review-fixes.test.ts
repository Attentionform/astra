import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../src/index';
import { withAdvice } from '../../../tests/helpers/advice';

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

const xml = async (doc: Document, part = 'word/document.xml'): Promise<string> => new AdmZip(await doc.toBuffer()).readAsText(part);
/** The id of the first block whose style or text matches. */
const idOf = async (doc: Document, pattern: RegExp): Promise<string> =>
  (await doc.inspect()).split('\n').map((l) => l.split(' | ')).find((c) => /^\d+$/.test(c[1] ?? '') && pattern.test(c.slice(4).join('|')))![0];

async function withTable(markdown = '| a | b |\n|---|---|\n| one | two |'): Promise<[Document, string]> {
  const doc = await Document.create({ markdown });
  return [doc, await idOf(doc, /table/i)];
}

/** The document again, with its body changed by hand. */
async function edited(doc: Document, change: (body: string) => string): Promise<Document> {
  const zip = new AdmZip(await doc.toBuffer());
  zip.updateFile('word/document.xml', Buffer.from(change(zip.readAsText('word/document.xml'))));
  return Document.open(zip.toBuffer());
}

async function withPicture(): Promise<[Document, string]> {
  const doc = await Document.create({ markdown: 'Before.\n\nAfter.' });
  await doc.batch([{ action: 'image', operation: 'insert', anchor: await idOf(doc, /Before/), fileData: PNG, width: '2in' }]);
  return [doc, await idOf(doc, /image|\[Image\]/i)];
}

const captionOf = (body: string, word: string): string => [...body.matchAll(/<w:p\b(?:(?!<\/w:p>).)*<\/w:p>/gs)].map((m) => m[0]).find((p) => p.includes(word))!;

describe('a table style keeps the colour an author chose', () => {
  it('removes only a light text colour that a removed dark shading carried', async () => {
    const [start] = await withTable('| a | b |\n|---|---|\n| one | two |');
    const shade = (body: string, word: string, fill: string, colour: string): string =>
      body.replace(new RegExp(`<w:tc>(?:(?!</w:tc>).)*>${word}</w:t>.*?</w:tc>`, 's'), (cell) =>
        cell.replace('</w:tcPr>', `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/></w:tcPr>`).replace(/<w:r>(?:<w:rPr>.*?<\/w:rPr>)?(<w:t[^>]*>)/, `<w:r><w:rPr><w:color w:val="${colour}"/></w:rPr>$1`));
    const doc = await edited(start, (body) => shade(shade(body, 'one', 'FFF2CC', 'C00000'), 'two', '1F3A5F', 'FFFFFF'));
    await doc.batch([{ action: 'namedStyle', operation: 'apply', target: await idOf(doc, /table/i), styleName: 'Booktabs' }]);
    const body = await xml(doc);
    expect(body).toContain('w:val="C00000"');
    expect(body).not.toContain('w:color w:val="FFFFFF"');
  });
});

describe('marked text in a table cell', () => {
  it('can be changed twice as a tracked edit', async () => {
    const [doc, table] = await withTable();
    for (const text of ['**bold**', '\\(x^2\\)', '*again*']) {
      await doc.batch([{ action: 'table', operation: 'updateCell', target: table, row: 2, col: 1, text, trackChanges: true }]);
    }
    expect((await doc.validate()).valid).toBe(true);
    expect(await doc.toMarkdown()).toContain('again');
  });

  it('leaves no empty paragraph behind in a cell that had two', async () => {
    const [start] = await withTable();
    const doc = await edited(start, (body) => body.replace(/(>one<\/w:t><\/w:r><\/w:p>)/, '$1<w:p><w:r><w:t>second</w:t></w:r></w:p>'));
    await doc.batch([{ action: 'table', operation: 'updateCell', target: await idOf(doc, /table/i), row: 2, col: 1, text: '**x**' }]);
    const cell = [...(await xml(doc)).matchAll(/<w:tc>.*?<\/w:tc>/gs)][2][0];
    expect(cell.match(/<w:p[ >/]/g)).toHaveLength(1);
  });

  it('leaves no empty paragraph once a tracked change to such a cell is accepted', async () => {
    const [start] = await withTable();
    const doc = await edited(start, (body) => body.replace(/(>one<\/w:t><\/w:r><\/w:p>)/, '$1<w:p><w:r><w:t>second</w:t></w:r></w:p>'));
    await doc.batch([{ action: 'table', operation: 'updateCell', target: await idOf(doc, /table/i), row: 2, col: 1, text: '**x**', trackChanges: true }]);
    await doc.batch([{ action: 'trackedChange', operation: 'acceptAll' }]);
    const cell = [...(await xml(doc)).matchAll(/<w:tc>.*?<\/w:tc>/gs)][2][0];
    expect(cell.match(/<w:p[ >/]/g)).toHaveLength(1);
    expect(cell).not.toContain('second');
  });
});

describe('the words of a caption', () => {
  it('reads marks in a tracked change of a picture caption and of a table caption', async () => {
    const [doc, picture] = await withPicture();
    await doc.batch([{ action: 'image', operation: 'setCaption', target: picture, captionText: 'Figure 1: Old' }]);
    const changed = await doc.batch([{ action: 'image', operation: 'setCaption', target: picture, captionText: 'Figure 1: **New**', trackChanges: true }]);
    const caption = captionOf(await xml(doc), 'New');
    expect(caption).not.toContain('**');
    expect(caption).toMatch(/<w:ins [^>]*>(?:(?!<\/w:ins>).)*<w:b\/>(?:(?!<\/w:ins>).)*New/s);
    expect(changed.revisionIds?.length).toBeGreaterThan(0);
    const [second, table] = await withTable();
    await second.batch([{ action: 'table', operation: 'setCaption', target: table, captionText: 'Table 1: Old' }]);
    await second.batch([{ action: 'table', operation: 'setCaption', target: table, captionText: 'Table 1: **New**', trackChanges: true }]);
    expect(captionOf(await xml(second), 'New')).not.toContain('**');
  });

  it('writes a link given to a caption that exists', async () => {
    const [doc, picture] = await withPicture();
    await doc.batch([{ action: 'image', operation: 'setCaption', target: picture, captionText: 'Figure 1: Old' }]);
    await doc.batch([{ action: 'image', operation: 'setCaption', target: picture, captionText: 'Figure 1: see [the site](https://example.com)' }]);
    const body = await xml(doc);
    expect(body).toContain('<w:hyperlink');
    expect(body).not.toContain('](https');
  });

  it('adds a new unlabelled picture caption as a tracked insertion that rejecting removes', async () => {
    const [doc, picture] = await withPicture();
    const added = await doc.batch([{ action: 'image', operation: 'setCaption', target: picture, captionText: 'Figure 1: Fresh', trackChanges: true }]);
    expect(added.revisionIds?.length).toBeGreaterThan(0);
    await doc.batch([{ action: 'trackedChange', operation: 'rejectAll' }]);
    expect(await doc.toMarkdown()).not.toContain('Fresh');
  });

  for (const kind of ['image', 'table'] as const) {
    it(`adds a new labelled ${kind} caption as one tracked insertion that rejecting removes whole`, async () => {
      const [doc, target] = kind === 'image' ? await withPicture() : await withTable();
      const word = kind === 'image' ? 'Figure' : 'Table';
      await doc.batch([{ action: kind, operation: 'setCaption', target, captionText: `${word} 1: Fresh`, label: 'x', trackChanges: true }]);
      const caption = captionOf(await xml(doc), 'Fresh');
      expect(caption).not.toContain('<w:del ');
      expect(caption).toContain(' SEQ ');
      expect((await doc.validate()).valid).toBe(true);
      await doc.batch([{ action: 'trackedChange', operation: 'rejectAll' }]);
      expect(await doc.toMarkdown()).not.toMatch(/Fresh|^\s*1\s*$/m);
    });
  }

  it('rewrites a tracked new numbered caption without a second number', async () => {
    const [doc, table] = await withTable();
    await doc.batch([{ action: 'table', operation: 'setCaption', target: table, captionText: 'Table 1: First', label: 'x', trackChanges: true }]);
    await doc.batch([{ action: 'table', operation: 'setCaption', target: table, captionText: 'Table 1: **Second**', trackChanges: true }]);
    await doc.batch([{ action: 'trackedChange', operation: 'acceptAll' }]);
    const caption = captionOf(await xml(doc), 'Second');
    expect(caption.match(/ SEQ /g)).toHaveLength(1);
    expect(caption).not.toContain('First');
    expect((await doc.validate()).valid).toBe(true);
  });

  it('numbers an existing caption with a label as a tracked change', async () => {
    const [doc, table] = await withTable();
    await doc.batch([{ action: 'table', operation: 'setCaption', target: table, captionText: 'Scores' }]);
    await doc.batch([{ action: 'table', operation: 'setCaption', target: table, captionText: 'Scores', label: 'tab:s', trackChanges: true }]);
    expect(captionOf(await xml(doc), 'Scores')).toContain(' SEQ ');
  });
});

describe('labels in composed Markdown', () => {
  it('refuses two footnote labels that are one name, with the line', async () => {
    const doc = await Document.create();
    await expect(doc.compose('A[^Note] B[^note]. See @fn:Note.\n\n[^Note]: first\n\n[^note]: second')).rejects.toThrow(/line 5.*used twice/s);
  });

  it('reads an indented citation definition as a citation', async () => {
    const doc = await Document.create();
    await doc.compose('As shown [@fig:x].\n\n  [@fig:x]: Smith 2020.');
    expect(await doc.toMarkdown()).toContain('Smith 2020');
  });
});

describe('a numbered equation follows its column', () => {
  it('is no wider than the column after the section gets two', async () => {
    const doc = await Document.create({ markdown: 'Text.\n\n$$\nx=1\n$$ {#eq:a}' });
    await doc.batch([{ action: 'section', operation: 'setColumns', sectionIndex: 1, columns: 2 }]);
    const widths = async (): Promise<number[]> => [...(await xml(doc)).matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => Number(m[1]));
    const narrow = await widths();
    expect(narrow.reduce((a, b) => a + b, 0)).toBeLessThanOrEqual(4320);
    expect([narrow[0], narrow[2]]).toEqual([900, 900]);
    await doc.batch([{ action: 'section', operation: 'setColumns', sectionIndex: 1, columns: 1 }]);
    expect((await widths()).reduce((a, b) => a + b, 0)).toBe(9360);
  });
});

describe('field.setLabel on a footnote', () => {
  const two = async (): Promise<[Document, string]> => {
    const doc = await Document.create({ markdown: 'One two.' });
    const id = await idOf(doc, /One two/);
    await doc.batch([{ action: 'footnote', operation: 'insert', anchor: id, text: 'first', offset: 3 }, { action: 'footnote', operation: 'insert', anchor: id, text: 'second', offset: 7 }]);
    return [doc, id];
  };

  it('labels the mark that the offset names', async () => {
    const [doc, id] = await two();
    await doc.batch([{ action: 'field', operation: 'setLabel', anchor: id, kind: 'fn', label: 'b', offset: 7 }]);
    expect(await xml(doc)).toMatch(/_Ref_fn_b"\/><w:r>(?:(?!<\/w:r>).)*<w:footnoteReference w:id="2"/s);
  });

  it('asks which one when there are two and no offset', async () => {
    const [doc, id] = await two();
    await expect(withAdvice(doc.batch([{ action: 'field', operation: 'setLabel', anchor: id, kind: 'fn', label: 'b' }]))).rejects.toThrow(/offset/);
  });
});

describe('the settings part that numbering settings need', () => {
  it('is registered when the file had none', async () => {
    const zip = new AdmZip(await (await Document.create({ markdown: 'Text.' })).toBuffer());
    zip.deleteFile('word/settings.xml');
    zip.updateFile('word/_rels/document.xml.rels', Buffer.from(zip.readAsText('word/_rels/document.xml.rels').replace(/<Relationship [^>]*Target="settings\.xml"\/>/, '')));
    zip.updateFile('[Content_Types].xml', Buffer.from(zip.readAsText('[Content_Types].xml').replace(/<Override PartName="\/word\/settings\.xml"[^>]*\/>/, '')));
    const doc = await Document.open(zip.toBuffer());
    await doc.batch([{ action: 'field', operation: 'setNumbering', restart: 'heading1' }]);
    expect(await xml(doc, 'word/_rels/document.xml.rels')).toContain('settings.xml');
    expect(await xml(doc, '[Content_Types].xml')).toContain('/word/settings.xml');
  });
});

describe('a formula deleted as a tracked change', () => {
  it('is not read as text of its paragraph any more', async () => {
    const [doc, table] = await withTable();
    await doc.batch([{ action: 'table', operation: 'setCaption', target: table, captionText: 'Table 1: Old \\(y_1\\)' }]);
    await doc.batch([{ action: 'table', operation: 'setCaption', target: table, captionText: 'Table 1: New', trackChanges: true }]);
    await doc.batch([{ action: 'table', operation: 'updateCell', target: table, row: 2, col: 1, text: '\\(z^3\\)', trackChanges: true }]);
    await doc.batch([{ action: 'table', operation: 'updateCell', target: table, row: 2, col: 1, text: '*three*', trackChanges: true }]);
    const read = await doc.inspect();
    expect(read).not.toContain('y_1');
    expect(read).not.toContain('z^3');
  });
});

describe('typewriter letters in a formula', () => {
  for (const command of ['mathtt', 'texttt']) {
    it(`writes \\${command} as Word's monospace letters`, async () => {
      const doc = await Document.create({ markdown: `$$ \\${command}{str} $$` });
      expect(await xml(doc)).toContain('<m:scr m:val="monospace"/>');
      expect(await doc.toMarkdown()).toContain(`\\${command}{str}`);
      expect((await doc.validate()).valid).toBe(true);
    });
  }
});

describe('replacing a formula that stands in a sentence', () => {
  const make = async (markdown: string) => {
    const doc = await Document.create({ markdown, compose: { dollarMath: true } });
    const rows = (await doc.inspect()).split('\n').map((l) => l.split(' | '));
    return [doc, rows.find((c) => /^\d+$/.test(c[1] ?? '') && c.slice(4).join('|').includes('Water'))![0]] as const;
  };

  for (const trackChanges of [false, true]) {
    it(`keeps the words around it${trackChanges ? ', tracked' : ''}`, async () => {
      const [doc, target] = await make('Water boils at $x^2$ degrees here.');
      await doc.batch([{ action: 'equation', operation: 'replace', target, latex: 'y^3', trackChanges }]);
      expect(await doc.toMarkdown()).toContain('Water boils at \\(y^3\\) degrees here.');
      expect((await doc.validate()).valid).toBe(true);
      if (trackChanges) {
        await doc.batch([{ action: 'trackedChange', operation: 'rejectAll' }]);
        expect(await doc.toMarkdown()).toContain('Water boils at \\(x^2\\) degrees here.');
      }
    });
  }

  it('asks which one when there are several, and changes the one that find names', async () => {
    const [doc, target] = await make('Water from $a_1$ to $b_2$ here.');
    await expect(doc.batch([{ action: 'equation', operation: 'replace', target, latex: 'c' }])).rejects.toThrow(/2 formulas/);
    await doc.batch([{ action: 'equation', operation: 'replace', target, find: 'b_2', latex: 'c_3' }]);
    expect(await doc.toMarkdown()).toContain('Water from \\(a_1\\) to \\(c_3\\) here.');
    await expect(withAdvice(doc.batch([{ action: 'equation', operation: 'replace', target, find: 'zz', latex: 'c' }]))).rejects.toThrow(/a_1/);
  });
});

describe('column widths of a table that exists, as shares', () => {
  it('takes shares of the table width, as a new table does', async () => {
    const doc = await Document.create({ markdown: '| a | b |\n| - | - |\n| 1 | 2 |' });
    const grid = async () => [...(await xml(doc)).matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => Number(m[1]));
    const whole = (await grid()).reduce((a, b) => a + b, 0);
    await doc.batch([{ action: 'table', operation: 'setColumnWidths', target: 'table:1', widths: ['30%', '70%'] }]);
    const [first, second] = await grid();
    expect(first).toBe(Math.round(whole * 0.3));
    expect(first + second).toBe(whole);
    await expect(doc.batch([{ action: 'table', operation: 'setColumnWidths', target: 'table:1', widths: ['3000', '70%'] }])).rejects.toThrow(/share/);
  });
});

describe('a caption given to a picture operation that writes none', () => {
  it('is refused with the operation that writes it, not dropped', async () => {
    const [doc, target] = await withPicture();
    await expect(withAdvice(doc.batch([{ action: 'image', operation: 'resize', target, width: '1in', captionText: 'Figure 1: Lost' }]))).rejects.toThrow(/setCaption/);
  });
});

describe('search and formulas', () => {
  it('shows a formula in the words of its paragraph, and finds words that stand around it', async () => {
    const doc = await Document.create({ markdown: 'Water from $a_1$ to $b_2$ boils.', compose: { dollarMath: true } });
    const [hit] = (await doc.search('boils')).matches;
    expect(hit.preview).toBe('Water from \\(a_1\\) to \\(b_2\\) boils.');
    expect(hit.preview.slice(hit.match.start, hit.match.end)).toBe('boils');
    const [around] = (await doc.search('Water from')).matches;
    expect(around.preview.slice(around.match.start, around.match.end)).toBe('Water from');
  });
});

describe('marked text in operations, when asked for', () => {
  const MARKED = 'Plain **bold** and \\(x^2\\) with [a link](https://example.org).';
  const make = async (markdown = 'Old words here.') => {
    const doc = await Document.create({ markdown });
    const rows = (await doc.inspect()).split('\n').map((l) => l.split(' | '));
    return [doc, rows.find((c) => /^\d+$/.test(c[1] ?? '') && c.slice(4).join('|').includes('words'))![0]] as const;
  };
  const marksIn = async (doc: Document) => {
    const body = await xml(doc);
    expect(body).toMatch(/<w:b\/>(?:(?!<\/w:r>).)*<w:t[^>]*>bold</s);
    expect(body).toContain('<m:oMath');
    expect(body).toContain('<w:hyperlink ');
    expect(body).not.toContain('**');
    expect((await doc.validate()).valid).toBe(true);
  };

  for (const trackChanges of [false, true]) {
    const label = trackChanges ? ', tracked' : '';
    it(`inserts a paragraph with its marks${label}`, async () => {
      const [doc, target] = await make();
      await doc.batch([{ action: 'insert', type: 'paragraph', anchor: target, position: 'after', text: MARKED, markdown: true, trackChanges }]);
      await marksIn(doc);
      if (trackChanges) {
        await doc.batch([{ action: 'trackedChange', operation: 'rejectAll' }]);
        expect(await doc.toMarkdown()).not.toContain('bold');
      }
    });

    it(`replaces a paragraph with marked text${label}`, async () => {
      const [doc, target] = await make();
      await doc.batch([{ action: 'replace', target, text: MARKED, markdown: true, trackChanges }]);
      await marksIn(doc);
      await doc.batch([{ action: 'trackedChange', operation: trackChanges ? 'rejectAll' : 'acceptAll' }]);
      expect(await doc.toMarkdown()).toContain(trackChanges ? 'Old words here.' : 'Plain **bold**');
    });

    it(`replaces a phrase with marked text and keeps the rest${label}`, async () => {
      const [doc, target] = await make();
      await doc.batch([{ action: 'replace', target, find: 'words', text: '**bold** \\(x^2\\) [a link](https://example.org)', markdown: true, trackChanges }]);
      await marksIn(doc);
      expect(await doc.toMarkdown()).toMatch(/Old .*\*\*bold\*\*.* here\./);
      if (trackChanges) {
        await doc.batch([{ action: 'trackedChange', operation: 'rejectAll' }]);
        expect(await doc.toMarkdown()).toContain('Old words here.');
      }
    });
  }

  it('reads marks in a footnote and in every match of a replaced phrase', async () => {
    const [doc, target] = await make('Some words, and more words.');
    await doc.batch([
      { action: 'replace', target, find: 'words', all: true, text: '*terms*', markdown: true },
      { action: 'footnote', anchor: target, text: 'See **this** \\(y\\).', markdown: true },
    ]);
    const out = await doc.toMarkdown();
    expect(out).toContain('*terms*, and more *terms*.');
    expect(out).toContain('**this**');
    expect((await doc.validate()).valid).toBe(true);
  });

  for (const trackChanges of [false, true]) {
    it(`rewrites a paragraph that holds a formula${trackChanges ? ', tracked' : ''}`, async () => {
      const doc = await Document.create({ markdown: 'Some $q$ words.', compose: { dollarMath: true } });
      const target = (await doc.inspect()).split('\n').map((l) => l.split(' | ')).find((c) => /^\d+$/.test(c[1] ?? ''))![0];
      await doc.batch([{ action: 'replace', target, text: 'C **d** \\(y\\).', markdown: true, trackChanges }]);
      expect(await doc.toMarkdown()).toContain('C **d** \\(y\\).');
      expect((await doc.validate()).valid).toBe(true);
      if (trackChanges) {
        await doc.batch([{ action: 'trackedChange', operation: 'rejectAll' }]);
        expect(await doc.toMarkdown()).toContain('Some \\(q\\) words.');
      }
    });
  }

  it('is an option of the library methods', async () => {
    const doc = await Document.create({ markdown: 'Old words here.' });
    await doc.replaceText('words', '**terms**', { markdown: true });
    await doc.addParagraph('A *second* line.', { markdown: true });
    const out = await doc.toMarkdown();
    expect(out).toContain('Old **terms** here.');
    expect(out).toContain('A *second* line.');
    expect(await xml(doc)).toMatch(/<w:i\/>/);
  });

  it('keeps the signs as typed without the key, and says how to have them read', async () => {
    const [doc, target] = await make();
    const reply = await doc.batch([{ action: 'replace', target, text: 'As \\(typed\\) **here**' }]);
    expect(reply.warnings.join(' ')).toContain('markdown: true');
    expect(await xml(doc)).toContain('**here**');
  });
});

describe('a break paragraph inserted in the same session', () => {
  it('takes text, and keeps its break', async () => {
    const doc = await Document.create({ markdown: 'Words.' });
    const first = async (pattern: RegExp) => (await doc.inspect()).split('\n').map((l) => l.split(' | ')).find((c) => /^\d+$/.test(c[1] ?? '') && pattern.test(c.slice(4).join('|')))![0];
    await doc.batch([{ action: 'insert', type: 'pageBreak', anchor: await first(/Words/), position: 'after' }]);
    const target = (await doc.inspect()).split('\n').map((l) => l.split(' | ')).filter((c) => /^\d+$/.test(c[1] ?? '')).at(-1)![0];
    await doc.batch([{ action: 'replace', target, text: '**After**', markdown: true }]);
    const body = await xml(doc);
    expect(body).toContain('w:type="page"');
    expect(body).toContain('>After</w:t>');
  });
});

describe('a start number', () => {
  const withTables = async () => {
    const doc = await Document.create({ markdown: '| a |\n| - |\n| 1 |\n\nBetween.\n\n| b |\n| - |\n| 2 |' });
    return doc;
  };

  it('numbers a caption from startAt, and the later ones count on', async () => {
    const doc = await withTables();
    await doc.batch([
      { action: 'table', operation: 'setCaption', target: 'table:1', captionText: 'Table: First', label: 'one', startAt: 3 },
      { action: 'table', operation: 'setCaption', target: 'table:2', captionText: 'Table: Second', label: 'two' },
    ]);
    const out = await doc.toMarkdown();
    expect(out).toContain('Table 3: First');
    expect(out).toContain('Table 4: Second');
    expect(await xml(doc)).toContain('SEQ Table \\* ARABIC \\r 3');
    await doc.batch([{ action: 'table', operation: 'setCaption', target: 'table:1', captionText: 'Table 3: First', label: 'one', startAt: 7 }]);
    expect(await doc.toMarkdown()).toContain('Table 8: Second');
    expect((await doc.validate()).valid).toBe(true);
  });

  it('is for a numbered caption: without label it is refused', async () => {
    const doc = await withTables();
    await expect(withAdvice(doc.batch([{ action: 'table', operation: 'setCaption', target: 'table:1', captionText: 'Table: First', startAt: 3 }]))).rejects.toThrow(/label/);
    await expect(withAdvice(doc.batch([{ action: 'insert', type: 'table', anchor: 'end', position: 'after', rows: [['x']], captionText: 'Table: Third', startAt: 3 }]))).rejects.toThrow(/label/);
  });

  it('goes with a picture that is inserted with its caption', async () => {
    const doc = await Document.create({ markdown: 'Before.' });
    await doc.batch([{ action: 'image', operation: 'insert', anchor: 'end', fileData: PNG, captionText: 'Figure: Plan', label: 'plan', startAt: 5 }]);
    expect(await doc.toMarkdown()).toContain('Figure 5: Plan');
  });

  it('goes with a table that is inserted with its caption, and is rejected with it', async () => {
    for (const label of [undefined, 'new']) {
      const doc = await Document.create({ markdown: 'Words.' });
      await doc.batch([{ action: 'insert', type: 'table', anchor: 'end', position: 'after', rows: [['x']], captionText: 'Table: Added', trackChanges: true, ...(label ? { label, startAt: 2 } : {}) }]);
      expect(await doc.toMarkdown()).toContain(label ? 'Table 2: Added' : 'Added');
      await doc.batch([{ action: 'trackedChange', operation: 'rejectAll' }]);
      expect(await doc.toMarkdown()).not.toContain('Added');
    }
  });

  it('says that a new start of a numbered caption is not tracked', async () => {
    const doc = await withTables();
    await doc.batch([{ action: 'table', operation: 'setCaption', target: 'table:1', captionText: 'Table: First', label: 'one' }]);
    const result = await doc.batch([{ action: 'table', operation: 'setCaption', target: 'table:1', captionText: 'Table 1: First', label: 'one', startAt: 9, trackChanges: true }]);
    expect(result.warnings?.join(' ')).toContain('not a tracked change');
  });

  it('sets where footnotes and endnotes start', async () => {
    const doc = await Document.create({ markdown: 'Words.' });
    const id = (await doc.inspect()).split('\n').map((l) => l.split(' | ')).find((c) => /^\d+$/.test(c[1] ?? ''))![0];
    await doc.batch([{ action: 'footnote', anchor: id, text: 'One.', startAt: 4, label: 'first' }, { action: 'endnote', anchor: id, text: 'End.', startAt: 2 }]);
    expect(await xml(doc)).toMatch(/<w:footnotePr><w:numStart w:val="4"\/><\/w:footnotePr><w:endnotePr><w:numStart w:val="2"\/><\/w:endnotePr>/);
    await doc.batch([{ action: 'field', operation: 'insertRef', anchor: id, label: 'first', kind: 'fn' }]);
    expect(await xml(doc)).toMatch(/NOTEREF[\s\S]*?<w:t[^>]*>4<\/w:t>/);
    await doc.batch([{ action: 'footnote', anchor: id, text: 'Two.', startAt: 1 }]);
    expect(await xml(doc)).toContain('<w:footnotePr><w:numStart w:val="1"/></w:footnotePr>');
    expect((await doc.validate()).valid).toBe(true);
  });
});

describe('the colour and size of list markers', () => {
  const made = () => Document.create({ markdown: '- one\n- two\n\nBetween.\n\nPlain.' });
  const ids = async (doc: Document, pattern: RegExp) => (await doc.inspect()).split('\n').map((l) => l.split(' | ')).filter((c) => /^\d+$/.test(c[1] ?? '') && pattern.test(c.slice(4).join('|'))).map((c) => c[0]);
  /** The first level of the definition that a paragraph with these words uses. */
  const level = async (doc: Document, words: string, index = 0) => {
    const zip = new AdmZip(await doc.toBuffer());
    const paragraph = zip.readAsText('word/document.xml').split('<w:p ').find((p) => p.includes(`>${words}<`))!;
    const numId = /<w:numId w:val="(\d+)"/.exec(paragraph)![1];
    const numbering = zip.readAsText('word/numbering.xml');
    const abstractId = new RegExp(`<w:num\\s[^>]*w:numId="${numId}"[^>]*>\\s*<w:abstractNumId w:val="(\\d+)"`).exec(numbering)![1];
    const abstract = numbering.split(`w:abstractNumId="${abstractId}"`)[1].split('</w:abstractNum>')[0];
    return abstract.split('<w:lvl ')[index + 1];
  };

  it('restyles the markers of an existing list', async () => {
    const doc = await made();
    await doc.batch([{ action: 'list', operation: 'setMarker', target: (await ids(doc, /one/))[0], markerColor: 'FF0000', markerSize: '14pt' }]);
    for (const index of [0, 1]) expect(await level(doc, 'two', index)).toMatch(/<w:color w:val="FF0000"\/><w:sz w:val="28"\/><w:szCs w:val="28"\/>/);
    expect((await doc.validate()).valid).toBe(true);
  });

  it('restyles one level, and lets a marker follow the text', async () => {
    const doc = await made();
    await doc.batch([{ action: 'list', operation: 'setMarker', target: (await ids(doc, /one/))[0], level: 1, markerColor: 'auto' }]);
    expect(await level(doc, 'one', 0)).not.toContain('<w:color');
    expect(await level(doc, 'one', 1)).toContain('<w:color');
  });

  it('gives a new list markers of its own, and leaves the others as they were', async () => {
    const doc = await made();
    await doc.batch([{ action: 'list', operation: 'create', listType: 'bullet', target: (await ids(doc, /Plain/))[0], markerColor: '00FF00' }]);
    expect(await level(doc, 'Plain.')).toContain('00FF00');
    expect(await level(doc, 'one')).not.toContain('00FF00');
    await doc.batch([{ action: 'list', operation: 'create', listType: 'numbered', start: 3, target: (await ids(doc, /Between/))[0], markerSize: 30 }]);
    expect(await level(doc, 'Between.')).toContain('<w:sz w:val="30"/>');
    expect((await doc.validate()).valid).toBe(true);
  });

  it('restyles the list that a paragraph takes from its style', async () => {
    const doc = await Document.create({ markdown: 'Plain.' });
    await doc.batch([{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'Styled item', style: 'List Bullet' }]);
    const target = (await doc.inspect()).split('\n').map((l) => l.split(' | ')).filter((c) => /^\d+$/.test(c[1] ?? '') || c[0].startsWith('_bk_')).at(-1)![0];
    await doc.batch([{ action: 'list', operation: 'setMarker', target, markerColor: '000000' }]);
    expect(await xml(doc, 'word/numbering.xml')).toContain('<w:color w:val="000000"/>');
  });

  it('refuses what it would not do', async () => {
    const doc = await made();
    const one = (await ids(doc, /one/))[0];
    await expect(withAdvice(doc.batch([{ action: 'list', operation: 'setMarker', target: one }]))).rejects.toThrow(/markerColor/);
    await expect(doc.batch([{ action: 'list', operation: 'setMarker', target: (await ids(doc, /Plain/))[0], markerColor: 'FF0000' }])).rejects.toThrow(/not in a list/);
    await expect(withAdvice(doc.batch([{ action: 'list', operation: 'remove', target: one, markerColor: 'FF0000' }]))).rejects.toThrow(/setMarker/);
    await expect(doc.batch([{ action: 'list', operation: 'setMarker', target: one, markerColor: 'FF0000', listType: 'numbered' }])).rejects.toThrow(/listType/);
  });
});
