/**
 * `astra create --template <file>` and `astra import --template <file>`: a Word file as the template. The file is only read; macros follow the policy for opening a
 * document; a destination that is the template, or a macro-enabled name for a stripped result, is refused; a typo in a built-in name gets the did-you-mean.
 */
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import AdmZip from 'adm-zip';
import { DocxParser } from '@attentionform/astra-engine';
import { run } from '../../packages/cli/src/cli';

const DOC = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const DOTX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml';
const DOTM = 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml';

let dir: string;
let errors: string[];
beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-tpl-'));
  errors = [];
  vi.spyOn(console, 'log').mockImplementation(() => undefined);
  vi.spyOn(console, 'error').mockImplementation((...a: unknown[]) => { errors.push(a.join(' ')); });
  vi.spyOn(process.stderr, 'write').mockImplementation((chunk: unknown) => { errors.push(String(chunk)); return true; });
});
afterEach(() => { vi.restoreAllMocks(); fs.rmSync(dir, { recursive: true, force: true }); });

function writeTemplate(name: string, type: string, macros = false): string {
  const zip = new AdmZip(DocxParser.createNewDocument('report').rezip());
  zip.updateFile('[Content_Types].xml', Buffer.from(zip.getEntry('[Content_Types].xml')!.getData().toString('utf8').replace(DOC, type), 'utf8'));
  if (macros) {
    zip.addFile('word/vbaProject.bin', Buffer.from('fake-vba-bytes', 'utf8'));
    zip.updateFile('[Content_Types].xml', Buffer.from(zip.getEntry('[Content_Types].xml')!.getData().toString('utf8').replace('</Types>', '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>'), 'utf8'));
    const rels = zip.getEntry('word/_rels/document.xml.rels')!.getData().toString('utf8');
    zip.updateFile('word/_rels/document.xml.rels', Buffer.from(rels.replace('</Relationships>', '<Relationship Id="rMacro" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>'), 'utf8'));
  }
  const file = path.join(dir, name);
  fs.writeFileSync(file, zip.toBuffer());
  return file;
}
const read = (file: string, part: string): string => new AdmZip(file).getEntry(part)?.getData().toString('utf8') ?? '';

describe('create --template <file>', () => {
  it('a .dotx makes a document, the file is not changed, and the note says Markdown is appended', async () => {
    const tpl = writeTemplate('company.dotx', DOTX);
    const before = fs.readFileSync(tpl);
    const dest = path.join(dir, 'out.docx');
    const md = path.join(dir, 'in.md');
    fs.writeFileSync(md, '# Notes\n\nA paragraph.\n');
    expect(await run(['create', dest, '--template', tpl, '--from-md', md])).toBe(0);
    expect(read(dest, '[Content_Types].xml')).toContain(DOC);
    expect(Buffer.compare(before, fs.readFileSync(tpl))).toBe(0);
    expect(errors.join('\n')).toContain('TEMPLATE_CUSTOM');
    expect(read(dest, 'word/document.xml')).toContain('A paragraph.');
  });

  it('a .dotm is refused with the macro parts named, and strip makes a plain document', async () => {
    const tpl = writeTemplate('company.dotm', DOTM, true);
    const dest = path.join(dir, 'out.docx');
    expect(await run(['create', dest, '--template', tpl])).toBe(1);
    expect(errors.join('\n')).toMatch(/vbaProject/);
    expect(fs.existsSync(dest)).toBe(false);
    expect(await run(['create', dest, '--template', tpl, '--strip-macros'])).toBe(0);
    expect(new AdmZip(dest).getEntries().some((e) => /vbaProject/.test(e.entryName))).toBe(false);
    expect(read(dest, '[Content_Types].xml')).toContain(DOC);
  });

  it('allow keeps the macros and needs a .docm name; strip cannot be written to a macro name', async () => {
    const tpl = writeTemplate('company.dotm', DOTM, true);
    errors.length = 0;
    expect(await run(['create', path.join(dir, 'x.docx'), '--template', tpl, '--allow-macros'])).toBe(2);
    expect(errors.join('\n')).toMatch(/\.docm/);
    errors.length = 0;
    const docmCode = await run(['create', path.join(dir, 'x.docm'), '--template', tpl, '--allow-macros']);
    expect(docmCode, errors.join('\n')).toBe(0);
    expect(read(path.join(dir, 'x.docm'), '[Content_Types].xml')).toContain('macroEnabled.main');
    errors.length = 0;
    expect(await run(['create', path.join(dir, 'y.docm'), '--template', tpl, '--strip-macros'])).toBe(2);
    expect(await run(['create', path.join(dir, 'z.docx'), '--template', tpl, '--allow-macros', '--strip-macros'])).toBe(2);
  });

  it('allow with Markdown keeps the macros in the written .docm, for create and for import', async () => {
    const tpl = writeTemplate('company.dotm', DOTM, true);
    const md = path.join(dir, 'in.md');
    fs.writeFileSync(md, '# Plan\n\nBody text.\n');
    errors.length = 0;
    expect(await run(['create', path.join(dir, 'md.docm'), '--template', tpl, '--allow-macros', '--from-md', md]), errors.join('\n')).toBe(0);
    expect(new AdmZip(path.join(dir, 'md.docm')).getEntry('word/vbaProject.bin')).toBeTruthy();
    expect(read(path.join(dir, 'md.docm'), 'word/document.xml')).toContain('Body text.');
    errors.length = 0;
    expect(await run(['import', md, '-o', path.join(dir, 'imp.docm'), '--template', tpl, '--allow-macros']), errors.join('\n')).toBe(0);
    expect(new AdmZip(path.join(dir, 'imp.docm')).getEntry('word/vbaProject.bin')).toBeTruthy();
  });

  it('a destination that is the template is refused and the macro flags need a macro template', async () => {
    const tpl = writeTemplate('company.docx', DOC);
    expect(await run(['create', tpl, '--template', tpl, '--force'])).toBe(2);
    expect(errors.join('\n')).toMatch(/is the template file itself/);
    errors.length = 0;
    expect(await run(['create', path.join(dir, 'a.docx'), '--template', 'report', '--strip-macros'])).toBe(2);
    expect(errors.join('\n')).toMatch(/built-in template "report" has none/);
  });

  it('a missing template file is an I/O error with a remedy, and a typo in a name gets the did-you-mean', async () => {
    errors.length = 0;
    expect(await run(['create', path.join(dir, 'a.docx'), '--template', path.join(dir, 'nope.dotx')])).toBe(1);
    expect(errors.join('\n')).toMatch(/E_IO|exist/);
    errors.length = 0;
    expect(await run(['create', path.join(dir, 'b.docx'), '--template', 'reprot'])).toBe(2);
    expect(errors.join('\n')).toMatch(/did you mean "report"/);
    expect(errors.join('\n')).toMatch(/or a Word file/);
  });

  it('page options reach every section of the file', async () => {
    const tpl = writeTemplate('company.docx', DOC);
    const dest = path.join(dir, 'a4.docx');
    expect(await run(['create', dest, '--template', tpl, '--page-size', 'A4'])).toBe(0);
    for (const m of read(dest, 'word/document.xml').matchAll(/<w:pgSz [^>]*>/g)) expect(m[0]).toContain('w:w="11906"');
    expect(errors.join('\n')).toMatch(/page size you gave was applied to all \d+ sections/);
    errors.length = 0;
    expect(await run(['create', path.join(dir, 'l.docx'), '--template', tpl, '--page-size', 'A4', '--landscape'])).toBe(0);
    expect(errors.join('\n')).toMatch(/page size and orientation you gave were applied to all \d+ sections/);
  });
});

describe('import --template <file>', () => {
  it('imports Markdown onto a Word file', async () => {
    const tpl = writeTemplate('company.dotx', DOTX);
    const md = path.join(dir, 'in.md');
    fs.writeFileSync(md, '# Notes\n\nImported paragraph.\n');
    const dest = path.join(dir, 'imp.docx');
    expect(await run(['import', md, '-o', dest, '--template', tpl])).toBe(0);
    expect(read(dest, 'word/document.xml')).toContain('Imported paragraph.');
    expect(read(dest, '[Content_Types].xml')).toContain(DOC);
  });
});
