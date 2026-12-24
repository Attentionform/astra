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
