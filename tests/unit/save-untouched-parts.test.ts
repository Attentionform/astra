/** Saving rewrites only what an edit changed, and what it writes declares the Word extensions it uses. */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, validateDocxBuffer } from '@attentionform/astra-engine';
import { declareIgnorableExtensions } from '../../packages/engine/src/ooxml/preserve';
import { inlinePicture, makeDocx } from '../helpers/make-docx';
import { untouchedDifferences } from '../helpers/same-content';

// Valid markup that a normaliser sorting everything would still rewrite: row properties in an order of the
// file's own, and a cell margin without the optional w:type.
const OWN_ROW = '<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>';
const OWN_MARGIN = '<w:tcMar><w:left w:w="100"/></w:tcMar>';
const TABLE =
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${OWN_ROW}<w:tc><w:tcPr>${OWN_MARGIN}</w:tcPr>` +
  '<w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
const run = (text: string, rPr = '') => `<w:r>${rPr}<w:t>${text}</w:t></w:r>`;
const BOLD = '<w:rPr><w:b/><w:sz w:val="28"/></w:rPr>';
const BODY = `<w:p>${run('target')}</w:p><w:p>${run('bystander', BOLD)}</w:p>${TABLE}<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${run('other')}</w:p>`;
const STYLES = `<w:style w:type="paragraph" w:styleId="Note"><w:name w:val="Note"/>${BOLD}</w:style>`;
const SOURCE = makeDocx({ body: BODY, styles: STYLES, header: `${TABLE}<w:p>${run('Confidential', BOLD)}</w:p>`, footnotes: '' });

async function open(buffer: Buffer) {
  const parser = new DocxParser(buffer);
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const idOf = (text: string) => {
    const found = [...parser.nodeMap.keys()].find((id) => parser.getNode(id)?.textContent === text);
    if (!found) throw new Error(`no node holds ${text}`);
    return found;
  };
  const apply = async (...operations: Array<Record<string, unknown>>) => {
    const result = await engine.executeBatch({ operations } as never);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    return result;
  };
  return { parser, ast, idOf, apply, save: () => parser.rezip(ast) };
}

const part = (buffer: Buffer, name: string) => new AdmZip(buffer).readFile(name)!;
const rootTag = (buffer: Buffer, name: string) => part(buffer, name).toString('utf8').match(/<w[^?!][^>]*>/)![0];

describe('saving after an edit', () => {
  it('rewrites the body and leaves every other part byte for byte', async () => {
    const doc = await open(SOURCE);
    await doc.apply({ action: 'replace', target: doc.idOf('target'), text: 'edited' });
    const saved = doc.save();
    expect(untouchedDifferences(SOURCE, saved, { changedParts: ['word/document.xml'], touched: (i) => i === 0 })).toEqual([]);
    expect(doc.parser.lastNormalizations).toEqual([]);
  });

  it('leaves the body alone when only the document properties change', async () => {
    const doc = await open(SOURCE);
    await doc.apply({ action: 'metadata', operation: 'setProperties', title: 'Quarterly' });
    const saved = doc.save();
    for (const name of ['word/document.xml', 'word/styles.xml', 'word/header1.xml']) {
      expect(part(saved, name).equals(part(SOURCE, name)), name).toBe(true);
    }
  });

  it('leaves a body with pictures numbered as Word numbers them', async () => {
    // Word gives every picture inside a drawing the id 0.
    const picture = (id: number) => `<w:r>${inlinePicture(id).replace(`<pic:cNvPr id="${id}"`, '<pic:cNvPr id="0"')}</w:r>`;
    const source = makeDocx({ body: `<w:p>${picture(11)}${picture(12)}</w:p>`, logo: true });
    const doc = await open(source);
    await doc.apply({ action: 'metadata', operation: 'setProperties', title: 'Quarterly' });
    expect(part(doc.save(), 'word/document.xml').equals(part(source, 'word/document.xml'))).toBe(true);
  });

  it('keeps ids the same across reloads of a body it did not rewrite', async () => {
    const first = await open(SOURCE);
    await first.apply({ action: 'metadata', operation: 'setProperties', title: 'Quarterly' });
    const second = await open(first.save());
    expect(second.idOf('bystander')).toBe(first.idOf('bystander'));
  });

  it('writes an edit that returns the body to how it was loaded, after an earlier save', async () => {
    const doc = await open(SOURCE);
    const id = doc.idOf('target');
    await doc.apply({ action: 'replace', target: id, text: 'changed' });
    doc.save();
    await doc.apply({ action: 'replace', target: id, text: 'target' });
    const xml = part(doc.save(), 'word/document.xml').toString('utf8');
    expect(xml).toContain('>target<');
    expect(xml).not.toContain('>changed<');
  });

  it('keeps valid markup of the file inside a part it rewrites', async () => {
    const doc = await open(SOURCE);
    await doc.apply({ action: 'style', target: doc.idOf('target'), italic: true, color: '0000FF', bold: true });
    const saved = doc.save();
    const xml = part(saved, 'word/document.xml').toString('utf8');
    expect(xml.indexOf('<w:b/>')).toBeLessThan(xml.indexOf('w:val="0000FF"'));
    expect(xml).toContain(OWN_ROW);
    expect(xml).toContain(OWN_MARGIN);
    expect(part(saved, 'word/header1.xml').equals(part(SOURCE, 'word/header1.xml'))).toBe(true);
    expect((await validateDocxBuffer(saved)).ok).toBe(true);
  });

  it('repairs markup the schema does not allow in a part no edit touched, and says so', async () => {
    const unsorted = '<w:rPr><w:b/><w:sz w:val="28"/><w:color w:val="FF0000"/></w:rPr>';
    const broken = makeDocx({
      body: `<w:p>${run('target')}</w:p>`,
      styles: `<w:style w:type="paragraph" w:styleId="Note"><w:name w:val="Note"/>${unsorted}</w:style>`,
      header: '<w:p><w:pPr><w:jc w:val="justify"/></w:pPr></w:p>',
    });
    const doc = await open(broken);
    await doc.apply({ action: 'replace', target: doc.idOf('target'), text: 'edited' });
    const saved = doc.save();
    expect(doc.parser.lastNormalizations.join('\n')).toMatch(/word\/styles\.xml: Reordered w:rPr[\s\S]*word\/header1\.xml: Rewrote w:jc/);
    expect((await validateDocxBuffer(saved)).ok).toBe(true);
    doc.save();
    expect(doc.parser.lastNormalizations).toEqual([]);
  });

  it('repairs a fixed sequence in the body, and says so', async () => {
    const broken = makeDocx({ body: `<w:p>${run('target')}</w:p><w:p><w:pPr><w:jc w:val="center"/><w:keepNext/></w:pPr>${run('wrong order')}</w:p>` });
    const doc = await open(broken);
    await doc.apply({ action: 'replace', target: doc.idOf('target'), text: 'edited' });
    const saved = doc.save();
    expect(part(saved, 'word/document.xml').toString('utf8')).toContain('<w:keepNext/><w:jc w:val="center"/>');
    expect(doc.parser.lastNormalizations.join('\n')).toContain('Reordered w:pPr');
    expect((await validateDocxBuffer(saved)).ok).toBe(true);
  });
});

describe('Word extension namespaces', () => {
  it('are declared ignorable on every part the save wrote', async () => {
    const doc = await open(SOURCE);
    await doc.apply(
      { action: 'replace', target: doc.idOf('target'), text: 'edited' },
      { action: 'comment', operation: 'insert', target: doc.idOf('other'), text: 'Please check.', author: 'Reviewer' },
    );
    const saved = doc.save();
    const names = new AdmZip(saved).getEntries().map((e) => e.entryName).filter((n) => /^word\/[^/]+\.xml$/.test(n));
    for (const name of names) {
      const xml = part(saved, name).toString('utf8');
      const used = [...new Set([...xml.matchAll(/[<\s](w14|w15|w16\w*|wp14):[A-Za-z]/g)].map((m) => m[1]))];
      if (used.length === 0 || part(SOURCE, name)?.equals(part(saved, name))) continue;
      const listed = rootTag(saved, name).match(/mc:Ignorable="([^"]*)"/)?.[1].split(' ') ?? [];
      expect(listed, name).toEqual(expect.arrayContaining(used));
    }
    const result = await validateDocxBuffer(saved, { officeVersion: 'Office2007' });
    expect(result.ok, JSON.stringify(result)).toBe(true);
  });

  it('adds to an existing list without repeating declarations', () => {
    const xml =
      '<?xml version="1.0"?><w:document xmlns:w="urn:w" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="urn:w14" mc:Ignorable="w14"><w:body><w:p w14:paraId="1" w15:x="2"/></w:body></w:document>';
    const once = declareIgnorableExtensions(xml);
    expect(once).toContain('mc:Ignorable="w14 w15"');
    expect(once.match(/xmlns:w14=/g)).toHaveLength(1);
    expect(once.match(/xmlns:mc=/g)).toHaveLength(1);
    expect(once.match(/xmlns:w15=/g)).toHaveLength(1);
    expect(declareIgnorableExtensions(once)).toBe(once);
  });

  it('knows every extension a current Word file uses', () => {
    const prefixes = ['w14', 'w15', 'w16', 'w16cex', 'w16cid', 'w16du', 'w16sdtdh', 'w16sdtfl', 'w16se', 'wp14'];
    const out = declareIgnorableExtensions(`<w:hdr xmlns:w="urn:w">${prefixes.map((p) => `<${p}:x/>`).join('')}</w:hdr>`);
    for (const prefix of prefixes) expect(out).toMatch(new RegExp(`xmlns:${prefix}="http://schemas\\.microsoft\\.com/`));
    expect(out.match(/mc:Ignorable="([^"]*)"/)![1].split(' ').sort()).toEqual([...prefixes].sort());
  });

  it('leaves a part without extensions exactly as it is', () => {
    const xml = '<?xml version="1.0"?><w:styles xmlns:w="urn:w"><w:style w:styleId="a"/></w:styles>';
    expect(declareIgnorableExtensions(xml)).toBe(xml);
  });

  it('handles a root element that closes itself', () => {
    expect(declareIgnorableExtensions('<w15:people w15:x="1"/>')).toMatch(/mc:Ignorable="w15"\/>$/);
  });
});
