/** Hidden text is text a reader does not see and anyone can switch on: sanitize removes or keeps it as told. */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { createAgentToolkit } from '../../packages/engine/src/agent/toolkit';
import { DocxParser } from '../../packages/engine/src/parser';
import { sanitizeDocxBuffer, findReviewContent, SanitizeChoiceError } from '../../packages/engine/src/sanitizer';
import { assertValidDocx } from '../../packages/engine/src/internal';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const docx = (body: string, change: { styles?: string; rels?: string; types?: string; parts?: Record<string, string | Buffer> } = {}): Buffer => {
  const zip = new AdmZip(DocxParser.createNewDocument('blank').rezip());
  const edit = (name: string, find: string, text: string) => zip.updateFile(name, Buffer.from(zip.readAsText(name).replace(find, text)));
  edit('word/document.xml', '<w:body>', `<w:body>${body}`);
  if (change.styles) edit('word/styles.xml', '</w:styles>', `${change.styles}</w:styles>`);
  if (change.rels) edit('word/_rels/document.xml.rels', '</Relationships>', `${change.rels}</Relationships>`);
  if (change.types) edit('[Content_Types].xml', '</Types>', `${change.types}</Types>`);
  for (const [name, data] of Object.entries(change.parts ?? {})) zip.addFile(name, Buffer.from(data));
  return zip.toBuffer();
};
const run = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (inner: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${inner}</w:p>`;
const remove = (input: Buffer) => sanitizeDocxBuffer(input, { hiddenText: 'remove' });
const everything = (buf: Buffer) => new AdmZip(buf).getEntries().map((e) => e.getData().toString('utf8')).join('\n');
const body = (buf: Buffer) => new AdmZip(buf).readAsText('word/document.xml');

describe('sanitize and hidden text', () => {
  const input = docx(p(run('Shown. ') + run('MARK-SECRET', '<w:vanish/>')));

  it('asks before it touches a document that holds hidden text', () => {
    expect(findReviewContent(input).hiddenText).toBe(1);
    expect(() => sanitizeDocxBuffer(input)).toThrow(SanitizeChoiceError);
    expect(() => sanitizeDocxBuffer(input)).toThrow(/hidden/);
  });

  it('removes it, keeps it, or removes it for a recipient, as told', async () => {
    const removed = remove(input);
    expect(everything(removed.buffer)).not.toContain('MARK-SECRET');
    expect(body(removed.buffer)).toContain('Shown.');
    expect(removed.report.removedHiddenText).toBe(1);
    expect(removed.report.kept.hiddenText).toBe(0);
    await assertValidDocx(removed.buffer, 'test');
    const kept = sanitizeDocxBuffer(input, { hiddenText: 'keep' });
    expect(everything(kept.buffer)).toContain('MARK-SECRET');
    expect(kept.report.kept.hiddenText).toBe(1);
    expect(everything(sanitizeDocxBuffer(input, { profile: 'recipient' }).buffer)).not.toContain('MARK-SECRET');
    expect(everything(sanitizeDocxBuffer(input, { profile: 'recipient', hiddenText: 'keep' }).buffer)).toContain('MARK-SECRET');
  });

  it('needs no choice when nothing is hidden', () => {
    expect(() => sanitizeDocxBuffer(docx(p(run('Shown.') + run(' also', '<w:vanish w:val="0"/>'))))).not.toThrow();
  });

  it('finds text that a style hides, and leaves text that switches the style off', () => {
    const styled = docx(p(run('MARK-SECRET'), '<w:pStyle w:val="Note"/>') + p(run('Shown.', '<w:vanish w:val="0"/>'), '<w:pStyle w:val="Note"/>') + p(run('MARK-CHAR', '<w:rStyle w:val="Aside"/>')), {
      styles:
        '<w:style w:type="paragraph" w:styleId="Base"><w:name w:val="Base"/><w:rPr><w:vanish/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Note"><w:name w:val="Note"/><w:basedOn w:val="Base"/></w:style><w:style w:type="character" w:styleId="Aside"><w:name w:val="Aside"/><w:rPr><w:vanish/></w:rPr></w:style>',
    });
    const out = remove(styled).buffer;
    expect(body(out)).not.toContain('MARK-');
    expect(body(out)).toContain('Shown.');
  });

  it('removes the line of a paragraph that is hidden with its end mark, and keeps a cell filled', async () => {
    const hidden = p(run('MARK-SECRET', '<w:vanish/>'), '<w:rPr><w:vanish/></w:rPr>');
    const table = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${hidden}</w:tc></w:tr><w:tr><w:trPr><w:hidden/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p(run('MARK-ROW'))}</w:tc></w:tr></w:tbl>`;
    const out = remove(docx(p(run('Shown.')) + hidden + table)).buffer;
    expect(body(out)).not.toContain('MARK-');
    expect(body(out).match(/<w:tr\b/g)).toHaveLength(1);
    await assertValidDocx(out, 'test');
  });

  it('keeps fields whole, and the hidden entry of an index', async () => {
    const hide = '<w:rPr><w:vanish/></w:rPr>';
    const entry = `<w:r>${hide}<w:fldChar w:fldCharType="begin"/></w:r><w:r>${hide}<w:instrText xml:space="preserve"> XE "term" </w:instrText></w:r><w:r>${hide}<w:fldChar w:fldCharType="end"/></w:r>`;
    const result = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF x </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('MARK-RESULT', '<w:vanish/>')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const source = docx(p(run('Shown.') + entry + result));
    const out = remove(source).buffer;
    expect(body(out)).toContain('XE "term"');
    expect(body(out)).not.toContain('MARK-');
    expect(body(out).match(/w:fldCharType="/g)).toHaveLength(5);
    await assertValidDocx(out, 'test');
  });

  it('takes the note, the link address and the picture that only hidden text leads to', async () => {
    const hide = '<w:vanish/>';
    const notes = `<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1">${p(run('MARK-NOTE'))}</w:footnote></w:footnotes>`;
    const source = docx(
      p(run('Shown.') + `<w:r><w:rPr>${hide}</w:rPr><w:footnoteReference w:id="1"/></w:r>` + `<w:hyperlink xmlns:r="${R}" r:id="rLink">${run('site', hide)}</w:hyperlink>`),
      {
        rels: `<Relationship Id="rNotes" Type="${R}/footnotes" Target="footnotes.xml"/><Relationship Id="rLink" Type="${R}/hyperlink" Target="https://MARK-ADDRESS.example/" TargetMode="External"/>`,
        types: '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
        parts: { 'word/footnotes.xml': notes },
      }
    );
    const out = remove(source).buffer;
    expect(everything(out)).not.toContain('MARK-');
    await assertValidDocx(out, 'test');
  });

  it('counts and removes hidden text in headers', () => {
    const header = `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${p(run('MARK-HEAD', '<w:vanish/>') + run('Head'))}</w:hdr>`;
    const source = docx('', {
      rels: `<Relationship Id="rHead" Type="${R}/header" Target="header1.xml"/>`,
      types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
      parts: { 'word/header1.xml': header },
    });
    expect(everything(remove(source).buffer)).not.toContain('MARK-HEAD');
  });
});

describe('the sanitize tool', () => {
  it('says how much hidden text it removed', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-hidden-'));
    const file = path.join(dir, 'h.docx');
    fs.writeFileSync(file, docx(p(run('Shown. ') + run('MARK-SECRET', '<w:vanish/>'))));
    const tools = createAgentToolkit({ roots: [dir], profile: 'full' });
    try {
      const opened = (await tools.call('open_document', { path: file })) as { result: { sessionId: string } };
      const reply = await tools.call('sanitize_document', { sessionId: opened.result.sessionId, hiddenText: 'remove' });
      expect(reply).toMatchObject({ ok: true, result: { removedHiddenText: 1 } });
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  });
});

const style = (type: string, id: string, inner: string) => `<w:style w:type="${type}" w:styleId="${id}"><w:name w:val="${id}"/>${inner}</w:style>`;
const cell = (text: string, more = '') => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${more}</w:tcPr>${p(run(text))}</w:tc>`;
const table = (tblPr: string, rows: string) => `<w:tbl><w:tblPr>${tblPr}<w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${rows}</w:tbl><w:p/>`;
const footnotes = (inner: string) => `<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${R}"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1">${inner}</w:footnote></w:footnotes>`;
const withNote = (bodyXml: string, note: string, extra: Record<string, string> = {}) =>
  docx(bodyXml, {
    rels: `<Relationship Id="rNotes" Type="${R}/footnotes" Target="footnotes.xml"/>`,
    types: '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
    parts: { 'word/footnotes.xml': footnotes(note), ...extra },
  });
const reference = (hidden: boolean) => `<w:r>${hidden ? '<w:rPr><w:vanish/></w:rPr>' : ''}<w:footnoteReference w:id="1"/></w:r>`;

// What is hidden in each case is what Microsoft Word reports for it (Range.Font.Hidden).
describe('hidden as Word decides it', () => {
  it('hides what a document-wide default hides, whatever else hides it too', () => {
    const zip = new AdmZip(docx(p(run('MARK-BOTH', '<w:rStyle w:val="HideC"/>'), '<w:pStyle w:val="HideP"/>') + p(run('Shown.'), '<w:pStyle w:val="ShowP"/>'), {
      styles: style('paragraph', 'HideP', '<w:rPr><w:vanish/></w:rPr>') + style('paragraph', 'ShowP', '<w:rPr><w:vanish w:val="0"/></w:rPr>') + style('character', 'HideC', '<w:rPr><w:vanish/></w:rPr>'),
    }));
    zip.updateFile('word/styles.xml', Buffer.from(zip.readAsText('word/styles.xml').replace(/<w:rPrDefault>\s*<w:rPr>/, '<w:rPrDefault><w:rPr><w:vanish/>')));
    const out = remove(zip.toBuffer()).buffer;
    expect(body(out)).not.toContain('MARK-');
    expect(body(out)).toContain('Shown.');
  });

  it('finds text that a table style hides in its first row only', () => {
    const first = table('<w:tblStyle w:val="HideFirst"/>', `<w:tr>${cell('MARK-FIRST')}</w:tr><w:tr>${cell('Shown.')}</w:tr>`);
    const out = remove(docx(first, { styles: style('table', 'HideFirst', '<w:tblStylePr w:type="firstRow"><w:rPr><w:vanish/></w:rPr></w:tblStylePr>') })).buffer;
    expect(body(out)).not.toContain('MARK-');
    expect(body(out)).toContain('Shown.');
  });

  it('does not give a text box the table style around its anchor', () => {
    const box = `<w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="s" style="width:90pt;height:30pt"><v:textbox><w:txbxContent>${p(run('Shown in box.'))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
    const source = docx(table('<w:tblStyle w:val="HideTbl"/>', `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p(box)}</w:tc></w:tr>`), { styles: style('table', 'HideTbl', '<w:rPr><w:vanish/></w:rPr>') });
    expect(body(remove(source).buffer)).toContain('Shown in box.');
  });
});

describe('what removal must not break or leave', () => {
  it('keeps a footnote that shown text still points at', async () => {
    const out = remove(withNote(p(run('Shown.') + reference(false) + reference(true)), p(run('Note stays.')))).buffer;
    expect(new AdmZip(out).readAsText('word/footnotes.xml')).toContain('Note stays.');
    await assertValidDocx(out, 'test');
  });

  it('takes the link address of a footnote that goes', () => {
    const rels = `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rL" Type="${R}/hyperlink" Target="https://MARK-ADDRESS.example/" TargetMode="External"/></Relationships>`;
    const out = remove(withNote(p(run('Shown.') + reference(true)), p(`<w:hyperlink r:id="rL">${run('site')}</w:hyperlink>`), { 'word/_rels/footnotes.xml.rels': rels })).buffer;
    expect(everything(out)).not.toContain('MARK-');
  });

  it('takes the address of a hidden link that holds part of a field', () => {
    const hide = '<w:rPr><w:vanish/></w:rPr>';
    const link = `<w:hyperlink xmlns:r="${R}" r:id="rL"><w:r>${hide}<w:fldChar w:fldCharType="begin"/><w:t>MARK-TEXT</w:t></w:r></w:hyperlink><w:r><w:instrText> REF x </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const out = remove(docx(p(run('Shown.') + link), { rels: `<Relationship Id="rL" Type="${R}/hyperlink" Target="https://MARK-ADDRESS.example/" TargetMode="External"/>` })).buffer;
    expect(everything(out)).not.toContain('MARK-');
    expect(body(out).match(/w:fldCharType="/g)).toHaveLength(2);
  });

  it('keeps the two ends of a bookmark whose paragraph goes', () => {
    const gone = p(`<w:bookmarkStart w:id="5" w:name="myRef"/>${run('MARK-GONE', '<w:vanish/>')}`, '<w:rPr><w:vanish/></w:rPr>');
    const out = remove(docx(gone + p(`${run('Shown.')}<w:bookmarkEnd w:id="5"/>`))).buffer;
    expect(body(out)).toContain('w:name="myRef"');
    expect(body(out)).not.toContain('MARK-');
  });

  it('lets the next row start a merged cell whose first row goes', async () => {
    const rows = `<w:tr><w:trPr><w:hidden/></w:trPr>${cell('MARK-ROW', '<w:vMerge w:val="restart"/>')}</w:tr><w:tr>${cell('Shown.', '<w:vMerge/>')}</w:tr>`;
    const out = remove(docx(table('', rows))).buffer;
    expect(body(out)).toContain('<w:vMerge w:val="restart"/>');
    await assertValidDocx(out, 'test');
  });
});

describe('faults the last review found', () => {
  const inControl = (rows: string) => `<w:sdt><w:sdtPr/><w:sdtContent>${rows}</w:sdtContent></w:sdt>`;
  const row = (text: string) => `<w:tr>${cell(text)}</w:tr>`;

  it.each([
    ['the only row is in a content control', 'lastRow', '0040', inControl(row('Shown.'))],
    ['a middle row is in a content control', 'band2Horz', '0000', row('Shown.') + inControl(row('MARK-SECOND')) + row('Third.')],
  ])('counts table rows right when %s', (_what, condition, look, rows) => {
    const source = docx(table(`<w:tblStyle w:val="T"/><w:tblLook w:val="${look}"/>`, rows), {
      styles: style('table', 'T', `<w:tblStylePr w:type="${condition}"><w:rPr><w:vanish/></w:rPr></w:tblStylePr>`),
    });
    const out = sanitizeDocxBuffer(source, { hiddenText: 'remove' }).buffer;
    // A row that is the only one is the last one; a row in the middle is where it is, control or not.
    if (condition === 'lastRow') expect(body(out)).not.toContain('Shown.');
    else {
      expect(body(out)).toContain('Shown.');
      expect(body(out)).toContain('Third.');
      expect(body(out)).not.toContain('MARK-');
    }
  });

  const link = (inner: string) => `<w:hyperlink xmlns:r="${R}" r:id="r.L">${inner}</w:hyperlink>`;
  const hidden = '<w:rPr><w:vanish/></w:rPr>';
  const begin = `<w:r><w:fldChar w:fldCharType="begin"/></w:r>`;
  const rest = `<w:r><w:instrText> REF x </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
  it.each([
    ['beside the field character', link(`${run('MARK-TEXT', '<w:vanish/>')}${begin}`)],
    ['inside an insertion', link(`<w:ins w:id="9" w:author="a" w:date="2026-01-01T00:00:00Z"><w:r>${hidden}<w:fldChar w:fldCharType="begin"/><w:t>MARK-TEXT</w:t></w:r></w:ins>`)],
  ])('takes the address of a hidden link with its text %s, whatever the id looks like', (_what, inner) => {
    const rels = `<Relationship Id="r.L" Type="${R}/hyperlink" Target="https://MARK-URL.example/" TargetMode="External"/><Relationship Id="rXL" Type="${R}/hyperlink" Target="https://kept.example/" TargetMode="External"/>`;
    const out = sanitizeDocxBuffer(docx(p(run('Shown.') + inner + rest) + p(`<w:hyperlink xmlns:r="${R}" r:id="rXL">${run('kept')}</w:hyperlink>`), { rels }), { hiddenText: 'remove', revisions: 'keep' }).buffer;
    expect(everything(out)).not.toContain('MARK-');
    expect(everything(out)).toContain('https://kept.example/');
  });

  it('never moves the start of a bookmark past its end', async () => {
    const gone = p(`<w:bookmarkStart w:id="5" w:name="myRef"/>${run('MARK-GONE', '<w:vanish/>')}`, '<w:rPr><w:vanish/></w:rPr>');
    const after = table('', `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p(`${run('cell')}<w:bookmarkEnd w:id="5"/>`)}</w:tc></w:tr>`);
    const out = remove(docx(p(run('Before.')) + gone + after)).buffer;
    expect(body(out).indexOf('w:name="myRef"')).toBeGreaterThan(-1);
    expect(body(out).indexOf('w:name="myRef"')).toBeLessThan(body(out).indexOf('<w:bookmarkEnd w:id="5"'));
    await assertValidDocx(out, 'test');
  });

  it('passes a merge on to every column it covered', () => {
    const rows = `<w:tr><w:trPr><w:hidden/></w:trPr>${cell('MARK-ROW', '<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>')}</w:tr><w:tr>${cell('a', '<w:vMerge/>')}${cell('b', '<w:vMerge/>')}</w:tr>`;
    const out = remove(docx(table('', rows).replace('<w:gridCol w:w="4000"/>', '<w:gridCol w:w="4000"/><w:gridCol w:w="4000"/>'))).buffer;
    expect(body(out).match(/<w:vMerge w:val="restart"\/>/g)).toHaveLength(2);
  });
});

describe('sanitize and hidden text in less common markup', () => {
  const hid = '<w:vanish/>';
  const tc = (inner: string, tcPr = '') => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${tcPr}</w:tcPr>${inner}</w:tc>`;
  const tbl = (rows: string, cols = 1, tblPr = '') => `<w:tbl><w:tblPr>${tblPr}<w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="4000"/>'.repeat(cols)}</w:tblGrid>${rows}</w:tbl>`;
  const hiddenTr = (cells: string) => `<w:tr><w:trPr><w:hidden/></w:trPr>${cells}</w:tr>`;
  const inControl = (row: string) => `<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>${row}</w:sdtContent></w:sdt>`;

  it.each([
    ['w:dir', '<w:dir w:val="rtl">', '</w:dir>'],
    ['w:bdo', '<w:bdo w:val="ltr">', '</w:bdo>'],
    ['w:customXml', '<w:customXml w:element="x">', '</w:customXml>'],
  ])('keeps visible text in %s under a hidden paragraph mark', (_name, open, close) => {
    const out = remove(docx(p(`${open}${run('MARK-SHOWN')}${close}`, '<w:rPr><w:vanish/></w:rPr>') + p(run('after'))));
    expect(body(out.buffer)).toContain('MARK-SHOWN');
  });

  it('passes a merge on from a hidden row that a content control holds', async () => {
    const input = docx(tbl(inControl(hiddenTr(tc(p(run('MARK-SECRET')), '<w:vMerge w:val="restart"/>') + tc(p(run('h'))))) + `<w:tr>${tc(p(''), '<w:vMerge/>')}${tc(p(run('visible')))}</w:tr>`, 2) + p(run('after')));
    const out = remove(input);
    expect(everything(out.buffer)).not.toContain('MARK-SECRET');
    expect(body(out.buffer)).toContain('<w:vMerge w:val="restart"/>');
    await assertValidDocx(out.buffer, 'test');
  });

  it('removes a table whose only row is hidden inside a content control', async () => {
    const out = remove(docx(tbl(inControl(hiddenTr(tc(p(run('MARK-SECRET')))))) + p(run('after'))));
    expect(everything(out.buffer)).not.toContain('MARK-SECRET');
    expect(body(out.buffer)).not.toContain('<w:tbl>');
    await assertValidDocx(out.buffer, 'test');
  });

  it('leaves a header its paragraph when its hidden table goes', async () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const input = docx(p(run('body')), {
      parts: { 'word/header1.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="${W}">${tbl(hiddenTr(tc(p(run('MARK-SECRET')))))}</w:hdr>` },
      rels: `<Relationship Id="rIdH1" Type="${R}/header" Target="header1.xml"/>`,
      types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
    });
    const out = remove(input);
    expect(everything(out.buffer)).not.toContain('MARK-SECRET');
    expect(new AdmZip(out.buffer).readAsText('word/header1.xml')).toMatch(/<w:p[ />]/);
  });

  it('finds and removes hidden equation text', async () => {
    const input = docx(p(run('A ') + `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><w:rPr>${hid}</w:rPr><m:t>MARK-SECRET</m:t></m:r></m:oMath>` + run(' B')));
    expect(findReviewContent(input).hiddenText).toBe(1);
    const out = remove(input);
    expect(everything(out.buffer)).not.toContain('MARK-SECRET');
    await assertValidDocx(out.buffer, 'test');
  });

  it('keeps a row shown when removing the hidden one above would let the table style hide it', async () => {
    const input = docx(tbl(hiddenTr(tc(p(run('row0')))) + `<w:tr>${tc(p(run('MARK-SHOWN')))}</w:tr><w:tr>${tc(p(run('row2')))}</w:tr>`, 1, '<w:tblStyle w:val="HideFirst"/>') + p(run('after')), {
      styles: '<w:style w:type="table" w:styleId="HideFirst"><w:name w:val="HideFirst"/><w:tblStylePr w:type="firstRow"><w:rPr><w:vanish/></w:rPr></w:tblStylePr></w:style>',
    });
    const out = remove(input);
    expect(body(out.buffer)).toContain('MARK-SHOWN');
    expect(findReviewContent(out.buffer).hiddenText).toBe(0);
    await assertValidDocx(out.buffer, 'test');
  });

  it('looks through a long table in time that grows with its rows', () => {
    const rows = Array.from({ length: 4000 }, (_, i) => `<w:tr>${tc(p(run(`r${i}`)))}</w:tr>`).join('');
    const input = docx(tbl(rows) + p(run('after')));
    const started = Date.now();
    findReviewContent(input);
    expect(Date.now() - started).toBeLessThan(4000);
  });
});
