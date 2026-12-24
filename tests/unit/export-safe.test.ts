/** An exported page or Markdown file runs nothing that the document holds. */
import { describe, expect, it } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import AdmZip from 'adm-zip';
import { run } from '../../packages/cli/src/cli';
import { DocxParser } from '../../packages/engine/src/parser';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const BAD = '&quot;&gt;&lt;script&gt;x&lt;/script&gt;';
const TEXT = 'see &lt;img src=x onerror=alert(1)&gt; and a &lt; b';

const exported = async (body: string, targets: string[], format: 'html' | 'markdown'): Promise<string> => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-export-safe-'));
  const zip = new AdmZip(DocxParser.createNewDocument('blank').rezip());
  const rels = targets.map((target, i) => `<Relationship Id="rIdL${i}" Type="${R}/hyperlink" Target="${target}" TargetMode="External"/>`).join('');
  zip.updateFile('word/_rels/document.xml.rels', Buffer.from(zip.readAsText('word/_rels/document.xml.rels').replace('</Relationships>', `${rels}</Relationships>`)));
  zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace('<w:body>', `<w:body>${body}`)));
  const [input, output] = [path.join(dir, 'a.docx'), path.join(dir, `a.${format}`)];
  zip.writeZip(input);
  try {
    expect(await run(['export', input, '--format', format, '-o', output])).toBe(0);
    return fs.readFileSync(output, 'utf8');
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
};
const link = (i: number, text: string) => `<w:p><w:hyperlink xmlns:r="${R}" r:id="rIdL${i}"><w:r><w:t>${text}</w:t></w:r></w:hyperlink></w:p>`;
const run_ = (text: string, props = '') => `<w:r><w:rPr>${props}</w:rPr><w:t>${text}</w:t></w:r>`;
const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:shd w:val="clear" w:fill="${BAD}"/></w:tcPr><w:p>${run_(TEXT, `<w:color w:val="${BAD}"/>`)}</w:p></w:tc></w:tr></w:tbl><w:p/>`;
const body = `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${run_(TEXT)}</w:p><w:p>${run_(TEXT)}</w:p>${cell}${link(0, 'bad')}${link(1, 'tabbed')}${link(2, 'good')}${link(3, 'mail')}`;
const targets = ['javascript:alert(1)', 'java&#9;script:alert(2)', 'https://example.com/a?b=1', 'mailto:a@b.example'];

describe('HTML export', () => {
  it('writes no script, no script link and no colour that is not one', async () => {
    const html = await exported(body, targets, 'html');
    expect(html).not.toMatch(/<script|<img src=x|javascript:|java\s*script:/i);
    expect(html).toContain('href="https://example.com/a?b=1"');
    expect(html).toContain('href="mailto:a@b.example"');
    expect(html).toContain('bad');
  });
});

describe('Markdown export', () => {
  it('writes no HTML and no script link from the text', async () => {
    const markdown = await exported(body, targets, 'markdown');
    expect(markdown).not.toMatch(/<img|<script|javascript:|java\s*script:/i);
    expect(markdown).toContain('a < b');
    expect(markdown).toContain('](https://example.com/a?b=1)');
  });
});
