/** A part is registered in the relationships and content types however another program wrote those two files. */
import AdmZip from 'adm-zip';
import { describe, expect, it } from 'vitest';
import { Document } from '../src/index';
import { applyGuideHeaderFooter } from '../src/style-guide/apply-header-footer';

const RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const MAIN = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

/** A file with a body only, and whatever relationships and overrides the test gives it. */
function file(relationships: string, overrides = ''): Buffer {
  const zip = new AdmZip();
  const add = (name: string, xml: string) => zip.addFile(name, Buffer.from(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${xml}`));
  add('[Content_Types].xml', `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MAIN}.document.main+xml"/>${overrides}</Types>`);
  add('_rels/.rels', `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${RELS}/officeDocument" Target="word/document.xml"/></Relationships>`);
  add('word/_rels/document.xml.rels', relationships ? `<Relationships xmlns="${PACKAGE}/relationships">${relationships}</Relationships>` : `<Relationships xmlns="${PACKAGE}/relationships"/>`);
  add('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Body</w:t></w:r></w:p><w:sectPr/></w:body></w:document>');
  return zip.toBuffer();
}

const read = (bytes: Buffer, name: string) => new AdmZip(bytes).readAsText(name);
const entries = (xml: string, pattern: RegExp) => [...xml.matchAll(pattern)].map((match) => match[1]);
const ids = (bytes: Buffer) => entries(read(bytes, 'word/_rels/document.xml.rels'), /\sId=["']([^"']+)["']/g);
const parts = (bytes: Buffer) => entries(read(bytes, '[Content_Types].xml'), /PartName=["']([^"']+)["']/g);
const unique = (list: string[]) => new Set(list).size === list.length;

// A page setup switch writes word/settings.xml and touches no other relationship, so nothing else rewrites the two files first.
const mirrored = async (bytes: Buffer): Promise<Buffer> => {
  const doc = await Document.open(bytes);
  await doc.batch([{ action: 'pageSetup', mirrorMargins: true }] as never);
  return doc.toBuffer();
};

describe('registering a part', () => {
  const single = `<Relationship Id='rId7' Type='${RELS}/settings' Target='settings.xml'/>`;

  it.each([
    ['no relationships yet (a self-closing root)', file('')],
    ['a settings relationship in single quotes and no settings part', file(single)],
    ['a settings content type in single quotes and no settings part', file('', `<Override PartName='/word/settings.xml' ContentType='${MAIN}.settings+xml'/>`)],
  ])('gives one settings relationship and content type: %s', async (_name, bytes) => {
    const saved = await mirrored(bytes);
    expect(entries(read(saved, 'word/_rels/document.xml.rels'), /Type=["'][^"']*\/(settings)["']/g)).toEqual(['settings']);
    expect(parts(saved).filter((part) => part === '/word/settings.xml')).toHaveLength(1);
    expect(unique(ids(saved))).toBe(true);
  });

  it.each([
    ['a self-closing root', ''],
    ['a relationship in single quotes', `<Relationship Id='rId1' Type='${RELS}/styles' Target='styles.xml'/>`],
  ])('adds the header of a style guide: %s', (_name, relationships) => {
    const zip = new AdmZip(file(relationships));
    applyGuideHeaderFooter(zip, { header: { left: 'Head' } } as never, { title: '', date: new Date(0) } as never);
    const saved = zip.toBuffer();
    const used = entries(read(saved, 'word/document.xml'), /r:id="([^"]+)"/g);
    expect(used).toHaveLength(1);
    expect(ids(saved)).toContain(used[0]);
    expect(unique(ids(saved))).toBe(true);
    expect(parts(saved)).toContain('/word/header1.xml');
  });
});
