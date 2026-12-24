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
    if (zip.getEntry('word/people.xml')) zip.updateFile('word/people.xml', Buffer.from(people));
    else zip.addFile('word/people.xml', Buffer.from(people));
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

describe('what sanitize must not break, and variants it must still catch', () => {
  const CORE = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
  async function base(): Promise<AdmZip> {
    const doc = await Document.create({ markdown: 'Plain text.' });
    const zip = new AdmZip(await doc.toBuffer());
    await doc.close();
    return zip;
  }
  const put = (zip: AdmZip, name: string, xml: string) => (zip.getEntry(name) ? zip.updateFile(name, Buffer.from(xml)) : zip.addFile(name, Buffer.from(xml)));
  const GUID = '{A1234567-8901-4234-5678-901234567890}';

  it('leaves identifiers alone: customXml item properties and ids in an embedded workbook', async () => {
    const zip = await base();
    const props = `<?xml version="1.0"?><ds:datastoreItem ds:itemID="${GUID}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs/></ds:datastoreItem>`;
    put(zip, 'customXml/itemProps1.xml', props);
    put(zip, 'customXml/item1.xml', `<?xml version="1.0"?><meta id="${GUID}"><ref>${GUID}</ref></meta>`);
    // Stored data that nothing shows is removed, so this one is shown by a control.
    put(zip, 'customXml/_rels/item1.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>');
    put(zip, 'word/document.xml', zip.readAsText('word/document.xml').replace('<w:body>', `<w:body><w:sdt><w:sdtPr><w:dataBinding w:xpath="/meta[1]/ref[1]" w:storeItemID="${GUID}"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>x</w:t></w:r></w:p></w:sdtContent></w:sdt>`));
    const book = new AdmZip();
    book.addFile('xl/worksheets/sheet1.xml', Buffer.from(`<worksheet xmlns:xr="urn:x" xr:uid="${GUID}"><sheetData/></worksheet>`));
    zip.addFile('word/embeddings/book.xlsx', book.toBuffer());
    for (const choices of [{}, { redactPii: true }]) {
      const out = new AdmZip(sanitizeDocxBuffer(zip.toBuffer(), choices).buffer);
      expect(out.readAsText('customXml/itemProps1.xml')).toBe(props);
      expect(out.readAsText('customXml/item1.xml')).toContain(`id="${GUID}"`);
      expect(out.readAsText('customXml/item1.xml')).toContain(`<ref>${GUID}</ref>`);
      expect(new AdmZip(out.readFile('word/embeddings/book.xlsx')!).readAsText('xl/worksheets/sheet1.xml')).toContain(GUID);
    }
  });

  it('leaves data that a content control shows, unless the text is to be redacted', async () => {
    const zip = await base();
    put(zip, 'customXml/itemProps1.xml', `<?xml version="1.0"?><ds:datastoreItem ds:itemID="${GUID}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>`);
    put(zip, 'customXml/item1.xml', '<?xml version="1.0"?><root><author>Jane Roe</author><mail>jane@acme.com</mail></root>');
    put(zip, 'customXml/_rels/item1.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>');
    const bound = `<w:sdt><w:sdtPr><w:dataBinding w:xpath="/root[1]/author[1]" w:storeItemID="${GUID}"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Jane Roe</w:t></w:r></w:p></w:sdtContent></w:sdt>`;
    put(zip, 'word/document.xml', zip.readAsText('word/document.xml').replace('<w:body>', `<w:body>${bound}`));
    const kept = new AdmZip(sanitizeDocxBuffer(zip.toBuffer()).buffer);
    expect(kept.readAsText('customXml/item1.xml')).toContain('<author>Jane Roe</author>');
    const redacted = new AdmZip(sanitizeDocxBuffer(zip.toBuffer(), { redactPii: true }).buffer);
    expect(redacted.readAsText('customXml/item1.xml')).not.toContain('jane@acme.com');
  });

  it('removes properties written with other prefixes, attributes, quotes or no content', async () => {
    const zip = await base();
    put(zip, 'docProps/core.xml', `<?xml version="1.0"?><x:coreProperties xmlns:x="${CORE}" xmlns:d="http://purl.org/dc/elements/1.1/"><d:creator>SECRET1</d:creator><d:title xml:lang="en">SECRET2</d:title><x:contentStatus>SECRET3</x:contentStatus></x:coreProperties>`);
    put(zip, 'docProps/app.xml', '<?xml version="1.0"?><ep:Properties xmlns:ep="urn:ep"><ep:Template xml:space="preserve">SECRET4</ep:Template><HyperlinkBase xml:space="preserve">SECRET5</HyperlinkBase><ep:Company>SECRET6</ep:Company></ep:Properties>');
    put(zip, 'docProps/custom.xml', `<?xml version="1.0"?><op:Properties xmlns:op="urn:op"><op:property fmtid="${GUID}" pid="2" name='SECRET7'/><op:property fmtid="${GUID}" pid="3" name="SECRET8"><v>x</v></op:property></op:Properties>`);
    const book = new AdmZip();
    book.addFile('docProps/custom.xml', Buffer.from('<Properties><property name="client"><v>SECRET9</v></property></Properties>'));
    zip.addFile('word/embeddings/book.xlsx', book.toBuffer());
    put(zip, 'word/settings.xml', zip.readAsText('word/settings.xml').replace('</w:settings>', '<w:attachedTemplate r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"></w:attachedTemplate></w:settings>'));
    put(zip, 'word/_rels/settings.xml.rels', "<?xml version=\"1.0\"?><Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate' Target='file:///C:/Users/SECRET10/a.dotx' TargetMode='External'></Relationship></Relationships>");
    const out = new AdmZip(sanitizeDocxBuffer(zip.toBuffer()).buffer);
    const all = out.getEntries().map((e) => (e.entryName.endsWith('.xlsx') ? new AdmZip(e.getData()).getEntries().map((i) => i.getData().toString()).join('') : e.getData().toString('utf8'))).join('');
    expect(all.match(/SECRET\d+/g)).toBeNull();
    expect(out.readAsText('word/settings.xml')).not.toContain('attachedTemplate');
  });

  it('counts no comment that sits in an XML comment', async () => {
    const zip = await base();
    zip.addFile('word/comments.xml', Buffer.from('<?xml version="1.0"?><w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><!-- <w:comment w:id="1"/> --></w:comments>'));
    expect(findReviewContent(zip.toBuffer()).comments).toBe(0);
  });
});
