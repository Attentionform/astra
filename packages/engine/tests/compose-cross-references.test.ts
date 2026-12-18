/** Labels and references written in Markdown. */
import { readReferences } from '../src/compose/references';
import { describe, it, expect } from 'vitest';
import { validateBuffer } from '@attentionform/ooxml-validator';
import { DocxParser } from '../src/parser';
import { Document } from '../src/index';
import AdmZip from 'adm-zip';
import { DOMParser } from '@xmldom/xmldom';
import { OperationEngine } from '../src/operation-engine';
import { compileMarkdown } from '../src/compose/compile';
import { convertAstToMarkdown } from '../src/export/markdown';
import { ToonGenerator } from '../src/toon';
import { fieldsIn } from '../src/operations/numbering';

const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

async function compose(markdown: string) {
  const parser = DocxParser.createNewDocument('blank');
  const engine = new OperationEngine(await parser.getAST(), parser);
  const result = await engine.executeBatch({ operations: compileMarkdown(markdown) as never });
  expect(result.success, JSON.stringify(result.errors)).toBe(true);
  const body = parser.getDocumentDom().getElementsByTagName('w:body')[0];
  const fields = fieldsIn(body).map((f) => `${f.instruction.trim().split(/\s+/)[0]}=${f.texts.map((t) => t.textContent).join('')}`);
  return { parser, body, fields, result, text: body.textContent ?? '' };
}

const PAPER = `# Model {#sec:model}

Attention is in @eq:att, see also [@eq:second] and @tab:res, @fig:arch, @sec:model.

$$
a = b \\label{eq:att}
$$

$$
c = d
$$ {#eq:second}

$$ e = f \\tag{A.1} $$

![Architecture](${PNG}){#fig:arch}

Table: Results {#tab:res}

| Model | Score |
| --- | --- |
| Ours (@eq:att) | 1 |

A claim.[^why] See note @fn:why on page @page:att.

[^why]: Because.
`;

describe('Markdown labels and references', () => {
  it('labels equations, figures, tables, headings and footnotes, and cites them, before or after', async () => {
    const { fields, text, parser } = await compose(PAPER);
    expect(fields.filter((f) => f.startsWith('SEQ'))).toEqual(['SEQ=1', 'SEQ=2', 'SEQ=1', 'SEQ=1']);
    expect(fields.filter((f) => f.startsWith('REF'))).toEqual(['REF=1', 'REF=2', 'REF=1', 'REF=1', 'REF=Model', 'REF=1']);
    expect(fields).toContain('NOTEREF=1');
    expect(fields).toContain('PAGEREF=1');
    expect(text).toContain('A.1');
    expect(text).not.toMatch(/[-]|@eq|\{#|\\label|\\tag/);
    expect((await validateBuffer(parser.rezip())).errors).toEqual([]);
  });

  it('leaves addresses, code and escaped @ alone', async () => {
    const { fields, text } = await compose('Mail me@sec:x.org, run `@eq:x`, write \\@eq:x.');
    expect(fields).toEqual([]);
    expect(text).toContain('@eq:x');
  });

  it('keeps a private-use character of the text apart from the reference marks', async () => {
    const icon = String.fromCharCode(0xe100);
    const { text, fields } = await compose(`Icon ${icon} and @eq:a.\n\n$$ a $$ {#eq:a}`);
    expect(text).toContain(`Icon ${icon} and `);
    expect(fields).toEqual(['REF=1', 'SEQ=1']);
  });

  it('refuses a reference to nothing, a label used twice and a label that labels nothing, with the line', () => {
    expect(() => compileMarkdown('One.\n\nSee @eq:gone.')).toThrow(/line 3.*nothing is labelled 'eq:gone'/);
    expect(() => compileMarkdown('# A {#sec:a}\n\n# B {#sec:A}')).toThrow(/line 3.*used twice/);
    expect(() => compileMarkdown('Some text {#fig:x}')).toThrow(/line 1.*does not label anything/);
  });
});

describe('numbered equations read back', () => {
  it('as display math with their label in Markdown, and as equations in inspect', async () => {
    const { parser } = await compose('$$ a = b $$ {#eq:one}\n\n$$ c \\tag{A.1} $$');
    const ast = await parser.getAST();
    const markdown = convertAstToMarkdown(ast, parser);
    expect(markdown).toContain('{#eq:one}');
    expect(markdown).toContain('\\tag{A.1}');
    expect(markdown).not.toContain('|');
    const generator = new ToonGenerator();
    const inspected = generator.renderToonText(generator.toon(ast));
    expect(inspected).toContain('(1) eq:one a=b');
    expect(inspected).toContain('[label:eq:one]');
  });
});

describe('captions', () => {
  it('stay with their picture when a captioned table follows, and with their table when text follows', async () => {
    const { body } = await compose(`![Picture](${PNG}){#fig:a}\n\nTable: Below {#tab:b}\n\n| A |\n| --- |\n| 1 |\n\n| C |\n| --- |\n| 2 |\n\nTable: Under {#tab:c}\n\nAfter.`);
    const blocks = Array.from(body.childNodes).map((c) => {
      const el = c as Element;
      if (el.tagName === 'w:tbl') return 'table';
      return el.getElementsByTagName?.('w:drawing').length ? 'picture' : Array.from(el.getElementsByTagName?.('w:t') ?? []).map((t) => t.textContent).join('');
    }).filter((text) => text !== '');
    expect(blocks).toEqual(['picture', 'Figure 1: Picture', 'Table 1: Below', 'table', 'table', 'Table 2: Under', 'After.']);
  });
});

describe('composed through the checked path', () => {
  it('passes the operation check that compose_document and Document.compose run', async () => {
    const doc = await Document.create();
    await doc.compose(PAPER);
    expect(await doc.toMarkdown()).toContain('{#eq:att}');
  });
});

describe('references in formatted paragraphs', () => {
  it('survive bold, math and a footnote in the same paragraph or heading', async () => {
    const doc = await Document.create();
    await doc.compose('# A **bold** model {#sec:m}\n\nSee **Eq.** @eq:a with \\(x_i\\), @sec:m and[^n] later @fn:n.\n\n$$ a $$ {#eq:a}\n\n[^n]: Note.');
    const xml = new AdmZip(await doc.toBuffer()).readAsText('word/document.xml');
    const body = new DOMParser().parseFromString(xml, 'text/xml').getElementsByTagName('w:body')[0] as unknown as Element;
    const fields = fieldsIn(body).map((f) => `${f.instruction.trim().split(/\s+/)[0]}=${f.texts.map((t) => t.textContent).join('')}`);
    expect(fields).toEqual(['REF=1', 'REF=A bold model', 'NOTEREF=1', 'SEQ=1']);
    expect(Array.from(body.getElementsByTagName('w:bookmarkStart')).map((b) => b.getAttribute('w:name'))).toEqual(
      expect.arrayContaining(['_Ref_sec_m', '_Ref_fn_n', '_Ref_eq_a']));
  });
});

describe('figure label placement', () => {
  it('is read on the image line or on the line below it', () => {
    for (const source of ['![A](a.png){#fig:a}', '![A](a.png)\n{#fig:a}']) {
      const read = readReferences(source);
      expect([...read.figures]).toEqual([[1, 'a']]);
      expect(read.source.trim()).toBe('![A](a.png)');
    }
  });
});

describe('a composed table caption', () => {
  it('is still in the document that was composed into, with and without a label', async () => {
    for (const source of ['Table: Mid {#tab:s}\n\n| A |\n|---|\n| 1 |\n\nEnd.\n', 'Intro.\n\nTable: Mid\n\n| A |\n|---|\n| 1 |\n']) {
      const doc = await Document.create();
      await doc.compose(source);
      expect(await doc.toMarkdown()).toMatch(/Table( 1)?: Mid/);
    }
  });
});

describe('found by a first-time user', () => {
  const xml = async (doc: Document, part = 'word/document.xml') => new AdmZip(await doc.toBuffer()).readAsText(part);

  it('keeps a footnote mark where it was written after inline math', async () => {
    const doc = await Document.create();
    await doc.compose('Aaa \\(\\frac{a}{b}\\) bbb.[^1] ccc.\n\n[^1]: note');
    expect(await doc.toMarkdown()).toContain('bbb.[^1] ccc.');
  });

  it('drops the note whose only mark was deleted with its paragraph', async () => {
    const doc = await Document.create();
    await doc.compose('Keep.\n\nGone.[^1]\n\n[^1]: SecretNoteText');
    const id = /^(\S+) \|.*Gone/m.exec(await doc.inspect())![1];
    await doc.batch([{ action: 'delete', target: id }]);
    expect(await xml(doc, 'word/footnotes.xml')).not.toContain('SecretNoteText');
  });

  it('does not ask Word to update page references on open, and warns about an unnumbered section', async () => {
    const doc = await Document.create();
    const composed = await doc.compose('# Plain {#sec:a}\n\nSee @sec:a on page @page:a.\n');
    expect(composed.warnings.join(' ')).toContain('no heading number');
    expect(await xml(doc, 'word/settings.xml')).not.toContain('updateFields');
    await expect(doc.batch([{ action: 'insert', type: 'paragraph', anchor: 'end', id: 'p', text: 'ab' }, { action: 'field', operation: 'insertRef', anchor: 'p', kind: 'sec', label: 'a', offset: 99 }])).rejects.toThrow(/past the end/);
  });
});

describe('a template takes the first heading as its title', () => {
  it('leaves a labelled first heading as a section that can be referred to', async () => {
    const doc = await Document.create({ template: 'research-paper' });
    await doc.compose('# Introduction {#sec:intro}\n\nSee @sec:intro.\n');
    const text = await doc.toMarkdown();
    expect(text).not.toContain('{#sec:intro} {#sec:intro}');
    expect(await doc.inspect()).toMatch(/\| Heading1 \| Introduction \|.*\[label:sec:intro\]/);
    expect(await doc.inspect()).toMatch(/\| DocumentTitle \| \[/);
  });

  it('counts the lines of an error from the start of the text, title included', async () => {
    const doc = await Document.create({ template: 'research-paper' });
    await expect(doc.compose('# A title\n\n*A subtitle*\n\nText.\n\nSee @eq:none.\n')).rejects.toThrow(/line 7\b/);
  });
});
