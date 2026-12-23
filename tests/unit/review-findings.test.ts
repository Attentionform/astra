/** Problems a second review found in the 0.6.0 blocker fixes. */
import { describe, it, expect, afterAll, beforeAll } from 'vitest';
import { mkdtempSync, rmSync, writeFileSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import AdmZip from 'adm-zip';
import { sanitizeDocxBuffer, findReviewContent, scrubDocxBuffer, sanitizeAppPropertiesXml } from '../../packages/engine/src/sanitizer';
import { resolveMcpStyleGuide } from '../../packages/engine/src/tool-layer/tools/compose-document';
import { withOnlyRoots } from '../../packages/engine/src/sandbox/extra-roots';
import { Document } from '../../packages/engine/src/index';

let mine: string;
let other: string;
beforeAll(() => {
  mine = mkdtempSync(join(tmpdir(), 'astra-rf-mine-'));
  other = mkdtempSync(join(tmpdir(), 'astra-rf-other-'));
  writeFileSync(join(other, 'guide.md'), '---\nname: theirs\n---\n');
});
afterAll(() => {
  rmSync(mine, { recursive: true, force: true });
  rmSync(other, { recursive: true, force: true });
});

const fixture = () => readFileSync(join(__dirname, '..', 'fixtures', 'word-revisions', 'delete-paragraph-comment-thread.docx'));
/** The same file with the Word namespace bound to another prefix, as some other programs write it. */
function otherPrefix(buf: Buffer): Buffer {
  const zip = new AdmZip(buf);
  for (const entry of zip.getEntries()) {
    if (!/^word\/(document|comments)\.xml$/.test(entry.entryName)) continue;
    const xml = entry.getData().toString('utf8').replace(/xmlns:w=/g, 'xmlns:wx=').replace(/<(\/?)w:/g, '<$1wx:').replace(/(\s)w:/g, '$1wx:');
    zip.updateFile(entry.entryName, Buffer.from(xml, 'utf8'));
  }
  return zip.toBuffer();
}

describe('a style guide beside a document from another folder', () => {
  it('is not read for a call that has its own roots', () => {
    expect(() => withOnlyRoots([mine], ':', () => resolveMcpStyleGuide('guide.md', { sessionFilePath: join(other, 'doc.docx') }))).toThrow(/outside|allowed/i);
  });
});

describe('what needs a choice', () => {
  it('is found also when the file binds the Word namespace to another prefix', () => {
    const file = otherPrefix(fixture());
    expect(findReviewContent(file)).toEqual(findReviewContent(fixture()));
    expect(() => sanitizeDocxBuffer(file)).toThrow(/Say what to do/);
  });

  it('is not found in an XML comment', async () => {
    const doc = await Document.create({ markdown: 'Plain.' });
    const zip = new AdmZip(await doc.toBuffer());
    await doc.close();
    zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace('<w:body>', '<w:body><!-- for example <w:del/> -->'), 'utf8'));
    expect(findReviewContent(zip.toBuffer()).revisions).toBe(0);
  });
});

describe('metadata that must go', () => {
  it('removes the account id of every kind of provider', () => {
    const zip = new AdmZip(fixture());
    const people =
      '<?xml version="1.0"?><w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">' +
      '<w15:person w15:author="A"><w15:presenceInfo w15:providerId="Windows Live" w15:userId="live-user-12345"/></w15:person></w15:people>';
    zip.getEntry('word/people.xml') ? zip.updateFile('word/people.xml', Buffer.from(people)) : zip.addFile('word/people.xml', Buffer.from(people));
    const out = new AdmZip(sanitizeDocxBuffer(zip.toBuffer(), { revisions: 'keep', comments: 'keep' }).buffer);
    expect(out.readAsText('word/people.xml')).not.toContain('live-user-12345');
  });

  it('removes the template name and editing time, and writes no name into company or manager', () => {
    const app = '<Properties><Template>SecretTemplate.dotm</Template><TotalTime>99</TotalTime><Company>Acme</Company><Manager>Jane</Manager></Properties>';
    const { xml } = sanitizeAppPropertiesXml(app, { zeroRetention: true, replacementAuthor: 'Legal Dept' });
    for (const gone of ['SecretTemplate', '99', 'Acme', 'Jane', 'Legal Dept']) expect(xml).not.toContain(gone);
  });

  it('keeps the low-level pass as it was without zeroRetention', () => {
    expect(scrubDocxBuffer(fixture()).report.ok).toBe(true);
  });
});

describe('hidden data in the other parts of a package', () => {
  const SECRET = 'jane.roe';
  async function leaky(): Promise<Buffer> {
    const doc = await Document.create({ markdown: 'Plain text.' });
    const zip = new AdmZip(await doc.toBuffer());
    await doc.close();
    const put = (name: string, xml: string) => (zip.getEntry(name) ? zip.updateFile(name, Buffer.from(xml)) : zip.addFile(name, Buffer.from(xml)));
    const edit = (name: string, from: RegExp, to: string) => put(name, zip.readAsText(name).replace(from, to));
    put('docProps/custom.xml', `<?xml version="1.0"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Client"><vt:lpwstr>${SECRET}</vt:lpwstr></property></Properties>`);
    edit('docProps/app.xml', /<\/Properties>/, `<HyperlinkBase>C:/Users/${SECRET}/</HyperlinkBase><TitlesOfParts><vt:vector xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes" size="1" baseType="lpstr"><vt:lpstr>${SECRET} merger</vt:lpstr></vt:vector></TitlesOfParts></Properties>`);
    edit('docProps/core.xml', /<\/cp:coreProperties>/, `<cp:contentStatus>${SECRET}</cp:contentStatus><cp:version>${SECRET}</cp:version></cp:coreProperties>`);
    put('customXml/item1.xml', `<?xml version="1.0"?><meta><owner>${SECRET}@acme.com</owner></meta>`);
    edit('word/settings.xml', /<\/w:settings>/, `<w:docVars><w:docVar w:name="who" w:val="${SECRET}"/></w:docVars></w:settings>`);
    const book = new AdmZip();
    book.addFile('docProps/core.xml', Buffer.from(`<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>${SECRET}</dc:creator></cp:coreProperties>`));
    put('word/embeddings/book.xlsx', '');
    zip.updateFile('word/embeddings/book.xlsx', book.toBuffer());
    return zip.toBuffer();
  }

  it('is removed for a recipient', async () => {
    const out = new AdmZip(sanitizeDocxBuffer(await leaky(), { profile: 'recipient' }).buffer);
    const left: string[] = [];
    for (const entry of out.getEntries()) {
      if (entry.entryName.endsWith('.xlsx')) {
        for (const inner of new AdmZip(entry.getData()).getEntries()) if (inner.getData().toString().includes(SECRET)) left.push(`${entry.entryName}!${inner.entryName}`);
      } else if (entry.getData().toString('utf8').includes(SECRET)) left.push(entry.entryName);
    }
    expect(left).toEqual([]);
    expect(out.readAsText('word/document.xml')).toContain('Plain text.');
  });
});
