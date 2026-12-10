// Blind evaluation ISS-06: a PII scrub redacted the text of a mailto: link but left the address in the link's
// relationship (word/_rels/document.xml.rels). The link must go, and its text stays (redacted).
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { sanitizeDocxBuffer } from '../../packages/engine/src/sanitizer';
import { validateDocxBuffer } from '../../packages/engine/src/ooxml/validator-gate';

const everyPart = (buf: Buffer): string =>
  new AdmZip(buf).getEntries().map((e) => e.getData().toString('utf8')).join('\n');

const withRels = (buf: Buffer, edit: (files: Map<string, string>) => void): Buffer => {
  const zip = new AdmZip(buf);
  const files = new Map(zip.getEntries().filter((e) => /\.(xml|rels)$/.test(e.entryName)).map((e) => [e.entryName, e.getData().toString('utf8')] as const));
  edit(files);
  for (const [name, text] of files) {
    if (zip.getEntry(name)) zip.updateFile(name, Buffer.from(text, 'utf8'));
    else zip.addFile(name, Buffer.from(text, 'utf8'));
  }
  return zip.toBuffer();
};

describe('a PII scrub removes links that carry personal data', () => {
  it('a mailto: link made from Markdown leaves no address anywhere, keeps its text, and stays valid', async () => {
    const doc = await Document.create({ markdown: 'Contact john@example.com or [Jane](mailto:jane.doe@example.org) today.\n\nSee [the site](https://example.com/docs).\n' });
    const source = await doc.toBuffer();
    expect(everyPart(source)).toContain('mailto:');
    const { buffer, report } = sanitizeDocxBuffer(source, { purgePII: true });
    const text = everyPart(buffer);
    expect(text).not.toContain('john@example.com');
    expect(text).not.toContain('jane.doe@example.org');
    expect(text).not.toMatch(/mailto:/i);
    // The link text is kept; a link with no personal data is kept.
    expect(text).toContain('Jane');
    expect(text).toContain('https://example.com/docs');
    expect(report.scannedParts).toContain('word/_rels/document.xml.rels');
    expect((await validateDocxBuffer(buffer)).errors).toEqual([]);
  });

  it('tel: links, an address inside a web link and an upper-case MAILTO: link are scrubbed too', async () => {
    const doc = await Document.create({ markdown: 'Call [us](tel:+15551234567) or [write](https://example.com/form?email=pat%40example.net).\n' });
    const source = withRels(await doc.toBuffer(), (files) => {
      // A link written by another program, with the scheme in capitals.
      const rels = files.get('word/_rels/document.xml.rels')!;
      files.set('word/_rels/document.xml.rels', rels.replace('</Relationships>', '<Relationship Id="rIdMail9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="MAILTO:boss@example.com" TargetMode="External"/></Relationships>'));
      const body = files.get('word/document.xml')!;
      files.set('word/document.xml', body.replace('<w:sectPr', '<w:p><w:hyperlink r:id="rIdMail9"><w:r><w:t>Boss</w:t></w:r></w:hyperlink></w:p><w:sectPr'));
    });
    const { buffer } = sanitizeDocxBuffer(source, { purgePII: true });
    const text = everyPart(buffer);
    for (const secret of ['5551234567', 'pat%40example.net', 'pat@example.net', 'boss@example.com', 'tel:', 'rIdMail9']) expect(text, secret).not.toContain(secret);
    expect(text).toContain('Boss');
    expect((await validateDocxBuffer(buffer)).errors).toEqual([]);
  });

  it('leaves the links alone when PII is not purged', async () => {
    const doc = await Document.create({ markdown: 'Write to [Jane](mailto:jane@example.org).\n' });
    const { buffer } = sanitizeDocxBuffer(await doc.toBuffer(), { purgePII: false });
    expect(everyPart(buffer)).toContain('mailto:jane@example.org');
  });
});
