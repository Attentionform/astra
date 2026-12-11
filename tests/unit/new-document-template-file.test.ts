/**
 * MCP new_document with a Word file as the template: read inside the allowed folders only, never written, macros by the policy for opening a document,
 * and a typo in a built-in name gets the did-you-mean.
 */
import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import AdmZip from 'adm-zip';
import { DocxParser } from '../../packages/engine/src/internal';
import { handleNewDocument } from '../../packages/engine/src/tool-layer/tools/new-document';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';

const DOC = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const DOTX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml';
const DOTM = 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml';

let dir: string;
beforeEach(() => { dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-newdoc-tpl-')); });
afterEach(() => { fs.rmSync(dir, { recursive: true, force: true }); });

function template(name: string, type: string, macros = false): string {
  const zip = new AdmZip(DocxParser.createNewDocument('report').rezip());
  let ct = zip.getEntry('[Content_Types].xml')!.getData().toString('utf8').replace(DOC, type);
  if (macros) {
    ct = ct.replace('</Types>', '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>');
    zip.addFile('word/vbaProject.bin', Buffer.from('fake-vba-bytes', 'utf8'));
    const rels = zip.getEntry('word/_rels/document.xml.rels')!.getData().toString('utf8');
    zip.updateFile('word/_rels/document.xml.rels', Buffer.from(rels.replace('</Relationships>', '<Relationship Id="rMacro" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>'), 'utf8'));
  }
  zip.updateFile('[Content_Types].xml', Buffer.from(ct, 'utf8'));
  const file = path.join(dir, name);
  fs.writeFileSync(file, zip.toBuffer());
  return file;
}

describe('new_document with a template file', () => {
  it('a .dotx gives an open document and a file that is a document, with the template untouched', async () => {
    const store = createMcpSessionStore();
    const tpl = template('company.dotx', DOTX);
    const before = fs.readFileSync(tpl);
    const outPath = path.join(dir, 'new.docx');
    const res = await handleNewDocument(store, { template: tpl, outPath, author: 'Dana Reyes' });
    expect(res.ok, JSON.stringify(res)).toBe(true);
    if (!res.ok) return;
    expect(res.template).toBe(tpl);
    expect(res.warnings?.join(' ')).toContain('TEMPLATE_CUSTOM');
    expect(new AdmZip(outPath).getEntry('[Content_Types].xml')!.getData().toString('utf8')).toContain(DOC);
    expect(Buffer.compare(before, fs.readFileSync(tpl))).toBe(0);
  });

  it('works in memory too', async () => {
    const res = await handleNewDocument(createMcpSessionStore(), { template: template('company.docx', DOC) });
    expect(res.ok, JSON.stringify(res)).toBe(true);
  });

  it('a template outside the allowed folders is refused', async () => {
    const res = await handleNewDocument(createMcpSessionStore(), { template: path.join(path.parse(process.cwd()).root, 'etc', 'nothing.dotx') });
    expect(res.ok).toBe(false);
    if (res.ok) return;
    expect(['E_SANDBOX', 'E_NOT_FOUND']).toContain(res.code);
  });

  it('a missing template file is E_NOT_FOUND with a remedy', async () => {
    const res = await handleNewDocument(createMcpSessionStore(), { template: path.join(dir, 'nope.dotx') });
    expect(res.ok).toBe(false);
    if (res.ok) return;
    expect(res.code).toBe('E_NOT_FOUND');
    expect(res.remedy).toMatch(/template path/);
  });

  it('a .dotm is refused by default with the way out, and strip makes a plain document', async () => {
    const tpl = template('company.dotm', DOTM, true);
    const refused = await handleNewDocument(createMcpSessionStore(), { template: tpl });
    expect(refused.ok).toBe(false);
    if (!refused.ok) {
      expect(refused.message).toMatch(/vbaProject/);
      expect(refused.remedy).toMatch(/stripMacros/);
      expect(refused.remedy).toMatch(/astra create --allow-macros/);
    }
    const stripped = await handleNewDocument(createMcpSessionStore(), { template: tpl, stripMacros: true, outPath: path.join(dir, 's.docx') });
    expect(stripped.ok, JSON.stringify(stripped)).toBe(true);
    const zip = new AdmZip(path.join(dir, 's.docx'));
    expect(zip.getEntries().some((e) => /vbaProject/.test(e.entryName))).toBe(false);
    expect(zip.getEntry('[Content_Types].xml')!.getData().toString('utf8')).toContain(DOC);
    // The tools write .docx only, so a macro-enabled name is refused.
    const docm = await handleNewDocument(createMcpSessionStore(), { template: tpl, stripMacros: true, outPath: path.join(dir, 's.docm') });
    expect(docm.ok).toBe(false);
  });

  it('the destination cannot be the template, and the macro flags need a macro file', async () => {
    const tpl = template('company.docx', DOC);
    const same = await handleNewDocument(createMcpSessionStore(), { template: tpl, outPath: tpl, force: true });
    expect(same.ok).toBe(false);
    if (!same.ok) expect(same.message).toMatch(/template file itself/);
    const builtIn = await handleNewDocument(createMcpSessionStore(), { template: 'report', stripMacros: true });
    expect(builtIn.ok).toBe(false);
    if (!builtIn.ok) expect(builtIn.message).toMatch(/built-in template 'report' has none/);
  });

  it('a typo in a built-in name gets the did-you-mean', async () => {
    const res = await handleNewDocument(createMcpSessionStore(), { template: 'reprot' });
    expect(res.ok).toBe(false);
    if (res.ok) return;
    expect(res.message).toMatch(/did you mean 'report'/);
    expect(res.remedy).toMatch(/path of a Word file/);
  });
});
