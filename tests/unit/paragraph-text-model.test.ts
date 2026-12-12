/**
 * Tabs, breaks, hyphens and symbols are characters of a paragraph's text: every edit keeps or removes them exactly as
 * the caller's text says, pictures and note marks keep their place, and every writer writes them as Word elements.
 */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import {
  DocxParser,
  OperationEngine,
  convertAstToHtml,
  convertAstToMarkdown,
  createBlankDocxBuffer,
  validateDocxBuffer,
} from '@attentionform/astra-engine';
import { buildRunModel } from '../../packages/engine/src/ooxml/run-model';
import { visibleText } from '../../packages/engine/src/ooxml/paragraph-text';

type Op = Record<string, unknown>;

async function load(body: string) {
  const zip = new AdmZip(createBlankDocxBuffer('blank'));
  // A function, so that a "$" in the body is not read as a replacement pattern.
  const xml = zip.readAsText('word/document.xml').replace(/<w:body>[\s\S]*?(<w:sectPr)/, (_all, sectPr: string) => `<w:body>${body}${sectPr}`);
  zip.updateFile('word/document.xml', Buffer.from(xml));
  const parser = new DocxParser(zip.toBuffer());
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const nodes = ast.sections[0].nodes;
  const run = async (...operations: Op[]) => {
    const out = await engine.executeBatch({ operations: operations as never });
    expect(out.success, JSON.stringify(out.errors)).toBe(true);
    return out;
  };
  return { parser, ast, engine, nodes, id: nodes[0].id, run };
}

const paragraph = (parser: DocxParser, index = 0) => parser.getDocumentDom().getElementsByTagName('w:p')[index] as unknown as Element;
const textOf = (parser: DocxParser, index = 0) => visibleText(paragraph(parser, index));
const documentXml = (parser: DocxParser) => parser.readDocumentXml();
const valid = async (parser: DocxParser) => {
  const result = await validateDocxBuffer(parser.rezip());
  expect(result.errors).toEqual([]);
};
const run = (content: string, properties = '') => `<w:r>${properties ? `<w:rPr>${properties}</w:rPr>` : ''}${content}</w:r>`;
const t = (text: string) => `<w:t xml:space="preserve">${text}</w:t>`;

const ELEMENTS: Array<[name: string, xml: string, character: string, written: string]> = [
  ['tab', '<w:tab/>', '\t', '<w:tab/>'],
  ['line break', '<w:br/>', '\n', '<w:br/>'],
  ['page break', '<w:br w:type="page"/>', '\f', '<w:br w:type="page"/>'],
  ['column break', '<w:br w:type="column"/>', '\v', '<w:br w:type="column"/>'],
  ['carriage return', '<w:cr/>', '\n', '<w:cr/>'],
  ['non-breaking hyphen', '<w:noBreakHyphen/>', '\u2011', '<w:noBreakHyphen/>'],
  ['soft hyphen', '<w:softHyphen/>', '\u00ad', '<w:softHyphen/>'],
  ['symbol', '<w:sym w:font="Wingdings" w:char="F0FC"/>', '\uf0fc', '<w:sym w:font="Wingdings" w:char="F0FC"/>'],
];

const PLACES: Array<[place: string, before: string, after: string]> = [
  ['start', '', 'alpha beta'],
  ['middle', 'alpha ', 'beta'],
  ['end', 'alpha beta', ''],
];

describe.each([false, true])('text edits around special characters (trackChanges: %s)', (trackChanges) => {
  const resolve = (operation: 'acceptAll' | 'rejectAll') => ({ action: 'trackedChange', operation });

  for (const [name, element, character, written] of ELEMENTS) {
    for (const [place, before, after] of PLACES) {
      const body = `<w:p>${before ? run(t(before)) : ''}${run(element)}${after ? run(t(after)) : ''}</w:p>`;
      const original = before + character + after;

      it(`keeps a ${name} at the ${place} when the words change`, async () => {
        const doc = await load(body);
        expect(doc.nodes[0].metadata.text).toBe(original);
        const next = original.replace('alpha', 'gamma');
        await doc.run({ action: 'replace', target: doc.id, text: next, trackChanges });
        expect(textOf(doc.parser)).toBe(next);
        expect(documentXml(doc.parser)).toContain(written);
        await valid(doc.parser);
        if (!trackChanges) return;
        await doc.run(resolve('rejectAll'));
        expect(textOf(doc.parser)).toBe(original);
      });

      it(`removes a ${name} at the ${place} when the new text has none`, async () => {
        const doc = await load(body);
        await doc.run({ action: 'replace', target: doc.id, text: before + after, trackChanges });
        expect(textOf(doc.parser)).toBe(before + after);
        await valid(doc.parser);
        if (!trackChanges) {
          expect(documentXml(doc.parser)).not.toContain(written);
          return;
        }
        await doc.run(resolve('acceptAll'));
        expect(textOf(doc.parser)).toBe(before + after);
        expect(documentXml(doc.parser)).not.toContain(written);
      });
    }
  }
});

describe('what is written for new text', () => {
  const TEXT = 'one\ttwo\nthree\r\nfour\u2011five';

  const expectElements = async (parser: DocxParser, part = 'word/document.xml') => {
    const xml = new AdmZip(parser.rezip()).readAsText(part);
    for (const element of ['<w:tab/>', '<w:br/>', '<w:noBreakHyphen/>']) expect(xml).toContain(element);
    expect(xml).not.toMatch(/<w:t[^>]*>[^<]*[\t\r\n\u2011][^<]*<\/w:t>/);
    await valid(parser);
  };

  it.each([
    ['replace', (id: string) => ({ action: 'replace', target: id, text: TEXT })],
    ['tracked replace', (id: string) => ({ action: 'replace', target: id, text: TEXT, trackChanges: true })],
    ['replace without formatting', (id: string) => ({ action: 'replace', target: id, text: TEXT, preserveFormatting: false })],
    ['insert', (id: string) => ({ action: 'insert', type: 'paragraph', anchor: id, position: 'after', text: TEXT })],
    ['hyperlink', (id: string) => ({ action: 'hyperlink', target: id, text: TEXT, url: 'https://example.com/' })],
  ])('%s writes elements', async (_name, op) => {
    const doc = await load(`<w:p>${run(t('start'))}</w:p>`);
    await doc.run(op(doc.id));
    await expectElements(doc.parser);
  });

  it('a comment keeps its tabs and lines, and reads them back', async () => {
    const doc = await load(`<w:p>${run(t('start'))}</w:p>`);
    await doc.run({ action: 'comment', operation: 'insert', target: doc.id, text: TEXT });
    await expectElements(doc.parser, 'word/comments.xml');
    const { listComments } = await import('../../packages/engine/src/ooxml/comments');
    expect(listComments(doc.parser.getZipAdapter())[0].text).toBe('one\ttwo\nthree\nfour\u2011five');
  });

  it.each(['\u0001', '\u0008', '\u001f'])('refuses a control character a Word file cannot hold (%j)', async (character) => {
    const doc = await load(`<w:p>${run(t('start'))}</w:p>`);
    const out = await doc.engine.executeBatch({ operations: [{ action: 'replace', target: doc.id, text: `a${character}b` }] as never });
    expect(out.success).toBe(false);
    expect(JSON.stringify(out.errors)).toContain('control character');
    expect(textOf(doc.parser)).toBe('start');
  });
});

describe('the edit stays where the text differs', () => {
  const BOLD = '<w:b/>';
  const shape = (parser: DocxParser) =>
    (Array.from(paragraph(parser).getElementsByTagName('w:r')) as Element[])
      .map((r) => [visibleText(r), r.getElementsByTagName('w:b').length > 0] as const)
      .filter(([text]) => text !== '');

  it.each([
    ['Total: ', '$1,000,000.', '$2,500,000.'],
    ['Country: ', 'U.S.A.', 'U.K.'],
    ['Ref: ', 'AB-12/34', 'AB-12/35'],
    ['Name: ', 'FULLNAME', 'Priya Raman'],
  ])('keeps "%s" bold and rewrites only the value', async (label, value, next) => {
    const body = `<w:p>${run(t(label), BOLD)}${run(t(value))}</w:p>`;
    const doc = await load(body);
    await doc.run({ action: 'replace', target: doc.id, text: label + next });
    expect(shape(doc.parser).filter(([, bold]) => bold).map(([text]) => text).join('')).toBe(label);
    expect(textOf(doc.parser)).toBe(label + next);

    const tracked = await load(body);
    await tracked.run({ action: 'replace', target: tracked.id, text: label + next, trackChanges: true });
    const xml = documentXml(tracked.parser);
    expect(xml.match(/<w:del /g)).toHaveLength(1);
    expect(xml.match(/<w:ins /g)).toHaveLength(1);
  });

  it('keeps a footnote mark and a picture between the label and the value', async () => {
    const doc = await load(`<w:p>${run(t('Legal name:'), BOLD)}${run('<w:footnoteReference w:id="1"/>')}${run(t('OLD'))}</w:p>`);
    await doc.run({ action: 'replace', target: doc.id, text: 'Legal name:Priya', trackChanges: false });
    const order = (Array.from(paragraph(doc.parser).getElementsByTagName('w:r')) as Element[])
      .map((r) => (r.getElementsByTagName('w:footnoteReference').length ? '[note]' : visibleText(r)))
      .join('');
    expect(order).toBe('Legal name:[note]Priya');
  });

  it('gives text typed into an empty paragraph the formatting of its paragraph mark', async () => {
    const doc = await load('<w:p><w:pPr><w:rPr><w:rFonts w:ascii="Courier New"/><w:color w:val="1F4E79"/></w:rPr></w:pPr></w:p>');
    await doc.run({ action: 'replace', target: doc.id, text: 'typed' });
    const written = paragraph(doc.parser).getElementsByTagName('w:r')[0].toString();
    expect(written).toContain('Courier New');
    expect(written).toContain('1F4E79');
    await valid(doc.parser);
  });

  it('keeps the formatting of each part of a table cell', async () => {
    const doc = await load(
      '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>' +
        `<w:tr><w:tc><w:p>${run(t('Total: '), BOLD)}${run(t('100'), '<w:i/>')}</w:p></w:tc></w:tr></w:tbl>`,
    );
    await doc.run({ action: 'table', operation: 'updateCell', target: doc.id, rowIndex: 1, columnIndex: 1, text: 'Total: 250' });
    const xml = documentXml(doc.parser);
    expect(xml).toMatch(/<w:b\/><\/w:rPr><w:t xml:space="preserve">Total: <\/w:t>/);
    expect(xml).toMatch(/<w:i\/><\/w:rPr><w:t[^>]*>250<\/w:t>/);
    await valid(doc.parser);
  });

  it('marks a paragraph deleted without losing what it would restore', async () => {
    const doc = await load(`<w:p>${run(t('Name:'), BOLD)}${run('<w:tab/>')}${run(t('Priya'), '<w:i/>')}</w:p>`);
    doc.parser.deleteTrackedChange(doc.id, 'Reviewer', '2026-01-01T00:00:00Z');
    expect(textOf(doc.parser)).toBe('');
    await valid(doc.parser);
    const again = new DocxParser(doc.parser.rezip());
    const ast = await again.getAST();
    const engine = new OperationEngine(ast, again);
    const out = await engine.executeBatch({ operations: [{ action: 'trackedChange', operation: 'rejectAll' }] as never });
    expect(out.success, JSON.stringify(out.errors)).toBe(true);
    expect(textOf(again)).toBe('Name:\tPriya');
    expect(documentXml(again)).toMatch(/<w:i\/>/);
  });
});

describe('a paragraph that holds only a break or a picture', () => {
  it('keeps the page break when new text is written to it', async () => {
    const doc = await load(`<w:p>${run('<w:br w:type="page"/>')}</w:p>`);
    const out = await doc.run({ action: 'replace', target: doc.id, text: 'Chapter two' });
    expect(textOf(doc.parser)).toBe('\fChapter two');
    expect(JSON.stringify(out)).toContain('the break was kept');
    await valid(doc.parser);
  });

  it.each([
    ['equation', '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>'],
    [
      'image',
      run('<w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData><a:blip/></a:graphicData></a:graphic></wp:inline></w:drawing>'),
    ],
  ])('stays an %s node with a tab beside its object', async (type, object) => {
    const doc = await load(`<w:p>${run('<w:tab/>')}${object}</w:p>`);
    expect(doc.nodes[0].type).toBe(type);
  });

  it('is still reported as a page break, with or without a tab beside it', async () => {
    for (const body of [run('<w:br w:type="page"/>'), run('<w:tab/>') + run('<w:br w:type="page"/>')]) {
      const doc = await load(`<w:p>${body}</w:p>`);
      expect(doc.parser.getStructuralSummary().nodes[0].type).toBe('pageBreak');
    }
  });
});

describe('exports read the same text', () => {
  it('does not split a word that a table cell holds in two runs', async () => {
    const doc = await load(
      '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>' +
        `<w:tr><w:tc><w:p>${run(t('Quar'), '<w:b/>')}${run(t('terly'))}</w:p></w:tc><w:tc><w:p>${run(t('A'))}${run('<w:tab/>')}${run(t('B'))}</w:p><w:p>${run(t('C'))}</w:p></w:tc></w:tr></w:tbl>`,
    );
    const html = convertAstToHtml(doc.ast, 'T', doc.parser);
    expect(html).toContain('Quarterly');
    expect(html).toContain('A B C');
    // Markdown keeps the bold of the half word, the tab as a space and the two paragraphs as two lines.
    expect(convertAstToMarkdown(doc.ast, doc.parser)).toContain('| **Quar**terly | A B<br>C |');
  });

  // What Word keeps between two runs of one word without showing anything.
  const italic = (text: string, extra = '') => `<w:r><w:rPr><w:i/></w:rPr>${extra}${t(text)}</w:r>`;
  const by = 'w:author="a" w:date="2026-01-01T00:00:00Z"';
  it.each([
    ['spell-check marks', `${italic('Quar')}<w:proofErr w:type="spellStart"/>${italic('terly')}<w:proofErr w:type="spellEnd"/>`],
    ['a page break hint', italic('Quar') + italic('terly', '<w:lastRenderedPageBreak/>')],
    ['a bookmark', `${italic('Quar')}<w:bookmarkStart w:id="1" w:name="b"/>${italic('terly')}<w:bookmarkEnd w:id="1"/>`],
    ['a comment range', `${italic('Quar')}<w:commentRangeStart w:id="3"/>${italic('terly')}<w:commentRangeEnd w:id="3"/>`],
    ['a tracked insertion', `${italic('Quar')}<w:ins w:id="2" ${by}>${italic('ter')}</w:ins>${italic('ly')}`],
    ['a tracked deletion', `${italic('Quar')}<w:del w:id="2" ${by}><w:r><w:rPr><w:i/></w:rPr><w:delText>x</w:delText></w:r></w:del>${italic('terly')}`],
    ['a content control', `${italic('Quar')}<w:sdt><w:sdtPr/><w:sdtContent>${italic('terly')}</w:sdtContent></w:sdt>`],
  ])('keeps an emphasised word whole across %s', async (_name, body) => {
    const doc = await load(`<w:p>${body}</w:p>`);
    expect(convertAstToMarkdown(doc.ast, doc.parser)).toContain('*Quarterly*');
  });

  it('reads moved text once, where it was moved to', async () => {
    const doc = await load(
      `<w:p><w:moveFrom w:id="5" ${by}>${run(t('Moved '))}${run('<w:tab/>')}</w:moveFrom>${run(t('stays '))}<w:moveTo w:id="7" ${by}>${run(t('Moved '))}</w:moveTo></w:p>` +
        '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:p>' +
        `<w:moveFrom w:id="8" ${by}>${run(t('gone '))}</w:moveFrom>${run(t('cell'))}</w:p></w:tc></w:tr></w:tbl>`,
    );
    expect(doc.nodes[0].metadata.text).toBe('stays Moved ');
    expect(doc.nodes[1].metadata.text).toBe('cell');
    const markdown = convertAstToMarkdown(doc.ast, doc.parser);
    expect(markdown).toContain('stays Moved');
    expect(markdown).not.toContain('Moved stays');
    expect(markdown).toContain('| cell |');
    // HTML shows tracked changes, so the old place is struck through rather than hidden.
    const html = convertAstToHtml(doc.ast, 'T', doc.parser);
    expect(html).toMatch(/<del class="tracked-del">(?:(?!<\/del>)[\s\S])*Moved/);
    expect(html).toMatch(/<ins class="tracked-ins">(?:(?!<\/ins>)[\s\S])*Moved/);
  });

  it('finds a match across text that a tracked change took out', async () => {
    const doc = await load(
      `<w:p>${run(t('Name:'))}<w:del w:id="2" ${by}>${run('<w:tab/>')}</w:del><w:moveFrom w:id="3" ${by}>${run(t('old '))}</w:moveFrom>${run(t('Priya'))}</w:p>`,
    );
    await doc.run({ action: 'style', target: doc.id, match: 'Name:Priya', properties: { bold: true }, trackChanges: false });
    expect(documentXml(doc.parser).match(/<w:b\/>/g)?.length).toBeGreaterThanOrEqual(2);
  });

  it.each([false, true])('keeps revision ids unique when styling part of a reformatted run (tracked: %s)', async (trackChanges) => {
    const doc = await load(`<w:p>${run(t('alpha beta gamma'), `<w:b/><w:rPrChange w:id="5" ${by}><w:rPr/></w:rPrChange>`)}</w:p>`);
    await doc.run({ action: 'style', target: doc.id, match: 'beta', properties: { italic: true }, trackChanges });
    const ids = [...documentXml(doc.parser).matchAll(/<w:rPrChange [^>]*w:id="(\d+)"/g)].map((m) => m[1]);
    expect(ids).toHaveLength(3);
    expect(new Set(ids).size).toBe(3);
    expect((await validateDocxBuffer(doc.parser.rezip())).errors).toEqual([]);
  });

  it('keeps revision ids unique when a note mark splits a reformatted run', async () => {
    const doc = await load(`<w:p>${run(t('alpha beta gamma'), `<w:b/><w:rPrChange w:id="5" ${by}><w:rPr/></w:rPrChange>`)}</w:p>`);
    await doc.run({ action: 'footnote', anchor: doc.id, text: 'note', offset: 8 });
    const ids = [...documentXml(doc.parser).matchAll(/<w:rPrChange [^>]*w:id="(\d+)"/g)].map((m) => m[1]);
    expect(ids.length).toBe(2);
    expect(new Set(ids).size).toBe(2);
    expect((await validateDocxBuffer(doc.parser.rezip())).errors).toEqual([]);
  });

  it('puts a space for a tab and a new line for a break', async () => {
    const doc = await load(`<w:p>${run(t('Name:') + '<w:tab/>' + t('Priya') + '<w:br/>' + t('Bristol'))}</w:p>`);
    expect(convertAstToMarkdown(doc.ast, doc.parser)).toContain('Name: Priya<br>Bristol');
    expect(convertAstToHtml(doc.ast, 'T', doc.parser)).toContain('Name: Priya<br/>Bristol');
  });
});

describe('random paragraphs', () => {
  let seed = 7;
  const random = (limit: number) => {
    seed = (seed * 1664525 + 1013904223) >>> 0;
    return (seed >>> 8) % limit;
  };
  const WORDS = ['alpha', 'beta', ' ', '.', ',', '$', '1', '000', '\u2011', '\t', '\n', '\f', '(', ')'];
  const randomText = () => Array.from({ length: random(9) }, () => WORDS[random(WORDS.length)]).join('');
  const FORMATS = ['', '<w:b/>', '<w:i/>', '<w:color w:val="FF0000"/>'];
  const XML: Record<string, string> = { '\t': '<w:tab/>', '\n': '<w:br/>', '\f': '<w:br w:type="page"/>', '\u2011': '<w:noBreakHyphen/>' };
  const content = (text: string) =>
    text.split(/([\t\n\f\u2011])/).filter(Boolean).map((piece) => XML[piece] ?? t(piece)).join('');

  it.each([false, true])('reads back what was written, and rejecting restores it (trackChanges: %s)', async (trackChanges) => {
    for (let round = 0; round < 150; round++) {
      const parts = Array.from({ length: 1 + random(4) }, () => ({ text: randomText(), format: FORMATS[random(FORMATS.length)] }));
      const before = parts.map((p) => p.text).join('');
      const next = randomText() + before.slice(0, random(before.length + 1)) + randomText();
      // Note marks and bookmarks between the runs are not text, so no edit may lose or double one.
      const marks = [run('<w:footnoteReference w:id="1"/>'), '<w:bookmarkStart w:id="5" w:name="b"/>', '<w:bookmarkEnd w:id="5"/>'];
      const placed = parts.map((p) => (p.text ? run(content(p.text), p.format) : '') + (random(3) ? '' : marks[0]));
      if (random(2)) {
        const from = random(placed.length);
        placed.splice(from, 0, marks[1]);
        placed.splice(from + 1 + random(placed.length - from), 0, marks[2]);
      }
      const body = placed.join('');
      const count = (xml: string) => ['footnoteReference', 'bookmarkStart', 'bookmarkEnd'].map((tag) => xml.split(`<w:${tag} `).length - 1);
      const doc = await load(`<w:p>${body}</w:p>`);
      // A paragraph that holds only breaks keeps them: that case has its own test above.
      if (/^[\f\v]+$/.test(before)) continue;
      const label = JSON.stringify({ round, parts, next });
      await doc.run({ action: 'replace', target: doc.id, text: next, trackChanges });
      expect(textOf(doc.parser), label).toBe(next);
      expect(buildRunModel(paragraph(doc.parser)).text, label).toBe(next);
      expect(count(documentXml(doc.parser)), label).toEqual(count(body));
      if (!trackChanges) continue;
      await doc.run({ action: 'trackedChange', operation: 'rejectAll' });
      expect(textOf(doc.parser), label).toBe(before);
      expect(count(documentXml(doc.parser)), label).toEqual(count(body));
    }
  }, 120_000);
});

describe('size', () => {
  it('edits a paragraph of thousands of runs in time that grows with its length', async () => {
    const time = async (count: number) => {
      const body = `<w:p>${Array.from({ length: count }, (_, i) => run(t(`word${i}`) + '<w:tab/>', i % 2 ? '<w:b/>' : '')).join('')}</w:p>`;
      const doc = await load(body);
      const text = doc.nodes[0].metadata.text.replace('word1\t', 'changed\t');
      const started = performance.now();
      await doc.run({ action: 'replace', target: doc.id, text });
      return performance.now() - started;
    };
    await time(200);
    const small = await time(1000);
    const large = await time(4000);
    // Four times the text; a quadratic edit would take sixteen times as long.
    expect(large).toBeLessThan(Math.max(small, 50) * 10);
  }, 120_000);
});
