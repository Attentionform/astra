/** `table:N` names the Nth table of the document where an id is asked for (UX-20). It is resolved when the call runs and is never returned as an id. */
import { describe, it, expect, vi, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, ToonGenerator, composeDocument } from '@attentionform/astra-engine';
import { run } from '../../packages/cli/src/cli';

const tbl = (inner: string) => `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr>${inner}</w:tc></w:tr></w:tbl>`;
const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

/** Two body tables; the first holds a table of its own, which has no number. */
function doc(): Buffer {
  const zip = new AdmZip(DocxParser.createNewDocument('blank').rezip());
  const body = p('Intro') + tbl(p('first') + tbl(p('nested')) + '<w:p/>') + p('Between') + tbl(p('second'));
  zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace(/<w:body>[\s\S]*?(<w:sectPr)/, `<w:body>${body}$1`)));
  return zip.toBuffer();
}
const open = async (bytes: Buffer = doc()) => {
  const parser = new DocxParser(bytes);
  const ast = await parser.getAST();
  return { parser, ast, engine: new OperationEngine(ast, parser) };
};
const xmlOf = (parser: DocxParser): string => new AdmZip(parser.rezip()).readAsText('word/document.xml');
afterEach(() => vi.restoreAllMocks());

describe('table:N', () => {
  it('names a body table in an edit, a cell address included', async () => {
    const { parser, engine } = await open();
    const res = await engine.executeBatch({ operations: [{ action: 'replace', target: 'table:2:r1c1', text: 'changed' }] });
    expect(res.errors).toEqual([]);
    expect(xmlOf(parser)).toContain('>changed<');
    expect(xmlOf(parser)).not.toContain('>second<');
  });

  it('is resolved against the document as it was when the call started', async () => {
    const { parser, ast, engine } = await open();
    const first = ast.sections.flatMap((s) => s.nodes).find((n) => n.type === 'table')!.id;
    const res = await engine.executeBatch({ operations: [{ action: 'delete', target: 'table:1' }, { action: 'replace', target: 'table:2:r1c1', text: 'changed' }] });
    expect(res.errors).toEqual([]);
    expect(xmlOf(parser)).toContain('>changed<');
    expect(JSON.stringify(res)).not.toContain('table:');
    expect(first).not.toContain('table:');
  });

  it('refuses a number that no table has, and lists the tables there are', async () => {
    const { engine } = await open();
    const res = await engine.executeBatch({ operations: [{ action: 'delete', target: 'table:3' }] });
    expect(res.success).toBe(false);
    const said = JSON.stringify(res.errors);
    expect(said).toMatch(/2 tables/);
    expect(said).toMatch(/Table 1 \(t_[0-9A-F]{8}\).*first/);
    expect(said).toMatch(/Table 2 \(t_[0-9A-F]{8}\).*second/);
  });

  it('is shown beside each body table when asked for, as inspect on the command line asks', async () => {
    const { ast } = await open();
    const toon = new ToonGenerator();
    expect(toon.renderToonText(toon.generateToon(ast))).not.toMatch(/\[table:/);
    const text = toon.renderToonText(toon.generateToon(ast, undefined, { tableNumbers: true }));
    expect(text).toMatch(/\[table:1\]/);
    expect(text).toMatch(/\[table:2\]/);
    expect(text).not.toMatch(/\[table:3\]/);
  });

  it('works as the anchor of compose and as the node inspect zooms to', async () => {
    const { parser } = await open();
    await composeDocument(parser, 'After the first table.\n', { anchor: 'table:1', position: 'after' });
    const xml = xmlOf(parser);
    expect(xml.indexOf('After the first table.')).toBeGreaterThan(xml.indexOf('nested'));
    expect(xml.indexOf('After the first table.')).toBeLessThan(xml.indexOf('Between'));
  });

  it('works on the command line', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-tsel-'));
    const file = path.join(dir, 't.docx');
    fs.writeFileSync(file, doc());
    const out: string[] = [];
    vi.spyOn(console, 'log').mockImplementation((...a: unknown[]) => { out.push(a.join(' ')); });
    vi.spyOn(console, 'error').mockImplementation(() => undefined);
    vi.spyOn(process.stdout, 'write').mockImplementation((c: unknown) => { out.push(String(c)); return true; });
    vi.spyOn(process.stderr, 'write').mockImplementation(() => true);
    expect(await run(['inspect', file, '--around', 'table:2', '--window', '1'])).toBe(0);
    expect(out.join('\n')).toContain('second');
    expect(out.join('\n')).not.toContain('Intro');
    expect(out.join('\n')).toContain('[table:2]');
    fs.rmSync(dir, { recursive: true, force: true });
  });
});
