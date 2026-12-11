/**
 * A Word file as a template: .docx, .dotx, .docm and .dotm. The file is only read, the new document keeps the styles and furniture of the file,
 * is retyped as a document, is stamped with the time it is made and the named author, and macros follow the policy for opening a document.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, composeDocument, validateDocxBuffer } from '../../packages/engine/src/internal';
import { isTemplateFileRef, isMacroTemplateName, retypeMainPartAsDocument, restampCoreProperties } from '../../packages/engine/src/templates/custom-template';

const DOC = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const DOTX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml';
const DOCM = 'application/vnd.ms-word.document.macroEnabled.main+xml';
const DOTM = 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml';

const text = (buf: Buffer, name: string): string => new AdmZip(buf).getEntry(name)?.getData().toString('utf8') ?? '';
const names = (buf: Buffer): string[] => new AdmZip(buf).getEntries().map((e) => e.entryName);

/** A company template made by a person: the report design, its own core properties and the given main content type. */
function companyTemplate(mainType: string, macros = false): Buffer {
  const zip = new AdmZip(DocxParser.createNewDocument('report').rezip());
  zip.updateFile('[Content_Types].xml', Buffer.from(text(zip.toBuffer(), '[Content_Types].xml').replace(DOC, mainType), 'utf8'));
  zip.updateFile('docProps/core.xml', Buffer.from(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    '<dc:title>Acme letterhead</dc:title><dc:creator>Acme Brand Team</dc:creator><cp:lastModifiedBy>Acme Brand Team</cp:lastModifiedBy><cp:revision>41</cp:revision>' +
    '<dcterms:created xsi:type="dcterms:W3CDTF">2019-03-04T10:00:00Z</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">2020-05-06T11:00:00Z</dcterms:modified></cp:coreProperties>', 'utf8'));
  if (macros) {
    zip.addFile('word/vbaProject.bin', Buffer.from('fake-vba-bytes', 'utf8'));
    zip.updateFile('[Content_Types].xml', Buffer.from(text(zip.toBuffer(), '[Content_Types].xml').replace('</Types>', '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>'), 'utf8'));
    const rels = zip.getEntry('word/_rels/document.xml.rels')!.getData().toString('utf8');
    zip.updateFile('word/_rels/document.xml.rels', Buffer.from(rels.replace('</Relationships>', '<Relationship Id="rMacro" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>'), 'utf8'));
  }
  return zip.toBuffer();
}

describe('what names a template file', () => {
  it('a file by its extension or a path separator, a name otherwise', () => {
    for (const f of ['company.dotx', 'a.DOCX', 'b.docm', 'c.dotm', './report', 'dir/report', 'dir\\report']) expect(isTemplateFileRef(f), f).toBe(true);
    for (const n of ['report', 'memo', 'reprot', 'technical-spec', 'blank']) expect(isTemplateFileRef(n), n).toBe(false);
    expect(isMacroTemplateName('x.dotm')).toBe(true);
    expect(isMacroTemplateName('x.dotx')).toBe(false);
  });
  it('retypes the main part, keeping the macro type only when the macros stay', () => {
    const ct = (t: string): string => `<Override PartName="/word/document.xml" ContentType="${t}"/>`;
    expect(retypeMainPartAsDocument(ct(DOTX), false)).toContain(DOC);
    expect(retypeMainPartAsDocument(ct(DOTM), true)).toContain(DOCM);
    expect(retypeMainPartAsDocument(ct(DOTM), false)).toContain(DOC);
    expect(retypeMainPartAsDocument(ct(DOCM), false)).toContain(DOC);
    expect(retypeMainPartAsDocument(ct(DOC), false)).toContain(DOC);
  });
  it('restamps the dates and the author, and adds a core part to a file that has none', () => {
    const at = new Date('2026-12-12T08:00:00Z');
    const xml = restampCoreProperties('<cp:coreProperties xmlns:cp="x"><dc:creator>Old</dc:creator></cp:coreProperties>', at, 'New <Person>');
    expect(xml).toContain('2026-12-12T08:00:00Z');
    expect(xml).toContain('New &lt;Person&gt;');
    expect(xml).toMatch(/xmlns:xsi=/);
    expect(restampCoreProperties(null, at, undefined)).toContain('<dcterms:created');
  });
});

describe('a Word file made into a new document', () => {
  it('a .dotx keeps the design of the file, becomes a document, is stamped now and named', async () => {
    const file = companyTemplate(DOTX);
    const p = DocxParser.createFromTemplateFile(file, { author: 'Dana Reyes' });
    const out = p.rezip();
    expect(text(out, '[Content_Types].xml')).toContain(DOC);
    expect(text(out, '[Content_Types].xml')).not.toContain(DOTX);
    // The file is a template and stays one: the input buffer was only read.
    expect(text(file, '[Content_Types].xml')).toContain(DOTX);
    // The design stays: styles, header and footer parts are those of the file.
    expect(text(out, 'word/styles.xml')).toContain('w:styleId="Heading1"');
    expect(names(out)).toEqual(expect.arrayContaining(['word/styles.xml', 'word/footer1.xml']));
    const core = text(out, 'docProps/core.xml');
    expect(core).toContain('Dana Reyes');
    expect(core).not.toContain('Acme Brand Team');
    expect(core).not.toContain('2019-03-04');
    expect(core).toContain('Acme letterhead');
    expect(core).toContain('<cp:revision>1</cp:revision>');
    const valid = await validateDocxBuffer(out);
    expect(valid.ok, JSON.stringify(valid.errors)).toBe(true);
  });

  it('without an author the file keeps its author and gets new dates', () => {
    const out = DocxParser.createFromTemplateFile(companyTemplate(DOC)).rezip();
    const core = text(out, 'docProps/core.xml');
    expect(core).toContain('Acme Brand Team');
    expect(core).not.toContain('2020-05-06');
    expect(text(out, '[Content_Types].xml')).toContain(DOC);
  });

  it('a .dotm is refused by default and the refusal names the macro parts and both ways out', () => {
    expect(() => DocxParser.createFromTemplateFile(companyTemplate(DOTM, true))).toThrow(/vbaProject/);
    try { DocxParser.createFromTemplateFile(companyTemplate(DOTM, true)); } catch (e) { expect(String((e as Error).message)).toMatch(/allow|strip/i); }
  });

  it('strip makes a plain document with no macro part', () => {
    const out = DocxParser.createFromTemplateFile(companyTemplate(DOTM, true), { stripMacros: true }).rezip();
    expect(names(out).some((n) => /vbaProject/i.test(n))).toBe(false);
    expect(text(out, '[Content_Types].xml')).toContain(DOC);
    expect(text(out, '[Content_Types].xml')).not.toContain('macroEnabled');
  });

  it('allow keeps the macros and makes a macro-enabled document', () => {
    const p = DocxParser.createFromTemplateFile(companyTemplate(DOTM, true), { allowMacros: true });
    const out = p.rezip();
    expect(names(out)).toContain('word/vbaProject.bin');
    expect(text(out, '[Content_Types].xml')).toContain(DOCM);
    expect(p.getMacroParts().length).toBeGreaterThan(0);
  });

  it('both macro choices together are refused', () => {
    expect(() => DocxParser.createFromTemplateFile(companyTemplate(DOTM, true), { allowMacros: true, stripMacros: true })).toThrow();
  });

  it('a file that is not a Word document is refused', () => {
    expect(() => DocxParser.createFromTemplateFile(Buffer.from('not a zip'))).toThrow();
  });

  it('Markdown composed onto it is appended after the content of the file, nothing replaced', async () => {
    const p = DocxParser.createFromTemplateFile(companyTemplate(DOTX));
    const before = (await p.getAST()).sections.flatMap((s) => s.nodes).length;
    const done = await composeDocument(p, '# Notes\n\nFirst paragraph.\n');
    expect(done.success).toBe(true);
    const after = (await p.getAST()).sections.flatMap((s) => s.nodes).length;
    expect(after).toBeGreaterThan(before);
    const all = p.getDocumentDom().documentElement.textContent ?? '';
    expect(all).toContain('Prepared for');
    expect(all).toContain('First paragraph.');
    expect(p.newDocumentWarnings.join(' ')).toContain('TEMPLATE_CUSTOM');
  });
});

describe('page options on a file template', () => {
  const sizes = (buf: Buffer): string[] => Array.from(text(buf, 'word/document.xml').matchAll(/<w:pgSz [^>]*>/g)).map((m) => m[0]);
  it('size and orientation reach every section, margins only the ones named, and the result says so', () => {
    const file = companyTemplate(DOC);
    const before = sizes(file).length;
    expect(before).toBeGreaterThan(1);
    const p = DocxParser.createFromTemplateFile(file, { page: { size: 'A4', orientation: 'landscape', margins: { left: '2cm' } } });
    const out = p.rezip();
    for (const s of sizes(out)) { expect(s).toContain('w:w="16838"'); expect(s).toContain('w:h="11906"'); expect(s).toContain('w:orient="landscape"'); }
    const mars = Array.from(text(out, 'word/document.xml').matchAll(/<w:pgMar [^>]*>/g)).map((m) => m[0]);
    for (const m of mars) expect(m).toContain('w:left="1134"');
    expect(p.newDocumentWarnings.join(' ')).toMatch(/applied to all \d+ sections/);
  });
  it('no page option leaves every section as the file has it, and a bad option is refused', () => {
    const file = companyTemplate(DOC);
    const out = DocxParser.createFromTemplateFile(file).rezip();
    expect(sizes(out)).toEqual(sizes(file));
    expect(() => DocxParser.createFromTemplateFile(file, { page: { size: 'A9' } })).toThrow(/page\.size/);
  });
});

describe('Document.create with a template file (SDK)', () => {
  it('reads the file, appends the Markdown, refuses macros by default and honours the macro options', async () => {
    const { Document } = await import('../../packages/engine/src/api/document');
    const fs = await import('fs');
    const os = await import('os');
    const path = await import('path');
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-sdk-tpl-'));
    try {
      const dotx = path.join(dir, 'company.dotx');
      fs.writeFileSync(dotx, companyTemplate(DOTX));
      const doc = await Document.create({ template: dotx, markdown: '# Plan\n\nAppended body.\n' });
      const bytes = await doc.toBuffer();
      expect(text(bytes, 'word/document.xml')).toContain('Appended body.');
      expect(text(bytes, '[Content_Types].xml')).toContain(DOC);
      const dotm = path.join(dir, 'company.dotm');
      fs.writeFileSync(dotm, companyTemplate(DOTM, true));
      await expect(Document.create({ template: dotm })).rejects.toMatchObject({ message: expect.stringMatching(/vbaProject/) });
      const stripped = await Document.create({ template: dotm, stripMacros: true });
      expect(names(await stripped.toBuffer()).some((n) => /vbaProject/.test(n))).toBe(false);
      const kept = await Document.create({ template: dotm, allowMacros: true });
      expect(names(await kept.toBuffer()).some((n) => /vbaProject/.test(n))).toBe(true);
      await expect(Document.create({ template: 'reprot' })).rejects.toMatchObject({ message: expect.stringMatching(/did you mean 'report'/) });
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  });
});
