/** Sanitize reads a part however it is encoded, and keeps the text on the page when it removes the property that the text is bound to. */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser } from '../../packages/engine/src/parser';
import { findReviewContent, sanitizeDocxBuffer } from '../../packages/engine/src/sanitizer';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const blank = (change: (zip: AdmZip) => void): Buffer => {
  const zip = new AdmZip(DocxParser.createNewDocument('blank').rezip());
  change(zip);
  return zip.toBuffer();
};
const put = (zip: AdmZip, name: string, data: Buffer) => (zip.getEntry(name) ? zip.updateFile(name, data) : zip.addFile(name, data));
const read = (buf: Buffer, name: string) => new AdmZip(buf).getEntry(name)!.getData();
const utf16 = (text: string, order: 'le' | 'be') => {
  const data = Buffer.from(`\uFEFF${text}`, 'utf16le');
  return order === 'le' ? data : data.swap16();
};

describe('a part in UTF-16', () => {
  it.each(['le', 'be'] as const)('is scrubbed and stays readable (%s)', (order) => {
    const item = '<?xml version="1.0" encoding="UTF-16"?><root><mail>jane@acme.com</mail></root>';
    const out = sanitizeDocxBuffer(blank((zip) => put(zip, 'customXml/store.xml', utf16(item, order))));
    const kept = read(out.buffer, 'customXml/store.xml').toString('utf8');
    expect(kept).not.toContain('\uFFFD');
    expect(kept).not.toContain('jane@acme.com');
    expect(kept).not.toContain('j\0a\0n\0e');
    expect(kept).toContain('encoding="UTF-8"');
  });

  it('counts for the choices that must be made', () => {
    const body = `<?xml version="1.0" encoding="UTF-16"?><w:document xmlns:w="${W}"><w:body><w:p><w:ins w:id="1" w:author="Jane"><w:r><w:t>new</w:t></w:r></w:ins></w:p></w:body></w:document>`;
    const docx = blank((zip) => put(zip, 'word/document.xml', utf16(body, 'le')));
    expect(findReviewContent(docx).revisions).toBe(1);
  });
});

describe('text that is bound to a property that is removed', () => {
  const stores = { core: '{6C3C8BC8-F283-45AE-878A-BAB7291924A1}', app: '{6668398D-A668-4E3E-A5EB-62B293D839F1}' };
  const bound = (store: string, xpath: string, text: string) =>
    `<w:sdt><w:sdtPr><w:dataBinding w:prefixMappings="" w:xpath="${xpath}" w:storeItemID="${store}"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:sdtContent></w:sdt>`;

  it('stays on the page, unbound, and the property is still emptied', () => {
    const docx = blank((zip) => {
      const body = read(zip.toBuffer(), 'word/document.xml').toString('utf8');
      const controls = bound(stores.core, '/ns1:coreProperties[1]/ns0:title[1]', 'Quarterly plan') + bound(stores.app, '/ns0:Properties[1]/ns0:Company[1]', 'Acme Legal');
      put(zip, 'word/document.xml', Buffer.from(body.replace('<w:body>', `<w:body>${controls}`)));
      const core = read(zip.toBuffer(), 'docProps/core.xml').toString('utf8').replace('</cp:coreProperties>', '<dc:title>Quarterly plan</dc:title></cp:coreProperties>');
      put(zip, 'docProps/core.xml', Buffer.from(core));
    });
    const out = sanitizeDocxBuffer(docx).buffer;
    const body = read(out, 'word/document.xml').toString('utf8');
    expect(body).toContain('Quarterly plan');
    expect(body).toContain('Acme Legal');
    expect(body).not.toContain('dataBinding');
    expect(read(out, 'docProps/core.xml').toString('utf8')).not.toContain('Quarterly plan');
  });

  it.each([
    ['with an end tag', `<w:dataBinding w:xpath="/ns1:coreProperties[1]/ns0:title[1]" w:storeItemID="${stores.core}"></w:dataBinding>`],
    ['with an XPath that names a store', `<w:dataBinding w:xpath="/a[@storeItemID='x' and 1>0]" w:storeItemID="${stores.core}"/>`],
    ['with a comment inside', `<w:dataBinding w:xpath="/a" w:storeItemID="${stores.core}"><!-- kept by a tool --></w:dataBinding>`],
    ['with character references', `<w:dataBinding w:xpath="/a" w:storeItemID="&#x7B;${stores.core.slice(1, -1)}&#125;"/>`],
    ['after an attribute of another namespace with the same name', `<w:dataBinding xmlns:foo="urn:x" foo:storeItemID="{0}" w:storeItemID="${stores.core}"/>`],
  ])('is unbound when the binding is written %s', (_name, binding) => {
    const docx = blank((zip) => {
      const body = read(zip.toBuffer(), 'word/document.xml').toString('utf8');
      const control = `<w:sdt><w:sdtPr>${binding}</w:sdtPr><w:sdtContent><w:p><w:r><w:t>Quarterly plan</w:t></w:r></w:p></w:sdtContent></w:sdt>`;
      put(zip, 'word/document.xml', Buffer.from(body.replace('<w:body>', `<w:body>${control}`)));
      const core = read(zip.toBuffer(), 'docProps/core.xml').toString('utf8').replace('</cp:coreProperties>', '<dc:title>Quarterly plan</dc:title></cp:coreProperties>');
      put(zip, 'docProps/core.xml', Buffer.from(core));
    });
    const body = read(sanitizeDocxBuffer(docx).buffer, 'word/document.xml').toString('utf8');
    expect(body).toContain('Quarterly plan');
    expect(body).not.toContain('dataBinding');
  });
});

describe('the preview picture of a document', () => {
  const type = 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail';
  it.each(['docProps/thumbnail.jpeg', 'docProps/preview.emf'])('is removed with what points to it (%s)', (name) => {
    const docx = blank((zip) => {
      put(zip, name, Buffer.from('ffd8ffe000104a464946', 'hex'));
      put(zip, '_rels/.rels', Buffer.from(read(zip.toBuffer(), '_rels/.rels').toString('utf8').replace('</Relationships>', `<Relationship Id="rIdT" Type="${type}" Target="${name}"/></Relationships>`)));
      put(zip, '[Content_Types].xml', Buffer.from(read(zip.toBuffer(), '[Content_Types].xml').toString('utf8').replace('</Types>', `<Override PartName="/${name}" ContentType="image/jpeg"/></Types>`)));
    });
    const out = sanitizeDocxBuffer(docx);
    const zip = new AdmZip(out.buffer);
    expect(zip.getEntry(name)).toBeNull();
    expect(zip.readAsText('_rels/.rels')).not.toContain('thumbnail');
    expect(zip.readAsText('[Content_Types].xml')).not.toContain(name);
    expect(out.report.filesTouched).toContain(name);
  });
});

describe('a preview picture written another way', () => {
  const type = 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail';
  const picture = Buffer.from('ffd8ffe000104a464946', 'hex');
  const pointed = (name: string, target: string) =>
    blank((zip) => {
      put(zip, name, picture);
      put(zip, '_rels/.rels', Buffer.from(read(zip.toBuffer(), '_rels/.rels').toString('utf8').replace('</Relationships>', `<Relationship Id="rIdT" Type="${type}" Target="${target}"/></Relationships>`)));
      put(zip, '[Content_Types].xml', Buffer.from(read(zip.toBuffer(), '[Content_Types].xml').toString('utf8').replace('</Types>', '<Default Extension="jpeg" ContentType="image/jpeg"/></Types>')));
    });

  it.each([
    ['docProps/preview.jpeg', './docProps/preview.jpeg'],
    ['docProps/preview.jpeg', 'docProps/../docProps/preview.jpeg'],
    ['docProps/preview.jpeg', '/DocProps/Preview.jpeg'],
    ['docProps/pre view.jpeg', 'docProps/pre%20view.jpeg'],
    ['docProps/preview.jpeg', 'docProps/preview&#46;jpeg'],
  ])('is removed: %s named as %s', (name, target) => {
    expect(new AdmZip(sanitizeDocxBuffer(pointed(name, target)).buffer).getEntry(name)).toBeNull();
  });

  it('stays when the body uses the same file, and only the preview relationship goes', () => {
    const docx = pointed('word/media/image1.jpeg', 'word/media/image1.jpeg');
    const zip = new AdmZip(docx);
    zip.updateFile('word/_rels/document.xml.rels', Buffer.from(zip.readAsText('word/_rels/document.xml.rels').replace('</Relationships>', '<Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.jpeg"/></Relationships>')));
    const out = new AdmZip(sanitizeDocxBuffer(zip.toBuffer()).buffer);
    expect(out.getEntry('word/media/image1.jpeg')).not.toBeNull();
    expect(out.readAsText('_rels/.rels')).not.toContain('thumbnail');
  });

  it('is removed from a workbook inside the document', () => {
    const inner = new AdmZip();
    inner.addFile('[Content_Types].xml', Buffer.from('<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'));
    inner.addFile('docProps/thumbnail.jpeg', picture);
    const name = 'word/embeddings/Microsoft_Excel_Worksheet.xlsx';
    const out = sanitizeDocxBuffer(blank((zip) => put(zip, name, inner.toBuffer()))).buffer;
    expect(new AdmZip(read(out, name)).getEntry('docProps/thumbnail.jpeg')).toBeNull();
  });
});
