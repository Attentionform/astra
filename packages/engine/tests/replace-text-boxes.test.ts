/**
 * Find-and-replace treats text box paragraphs separately from their anchor paragraph,
 * updates both mc:Choice and mc:Fallback copies as one occurrence, and keeps
 * inspect / metadata.text unchanged.
 */
import AdmZip from 'adm-zip';
import { describe, expect, it } from 'vitest';
import { Document } from '../src/index';

const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
const WPS = 'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';
const V = 'xmlns:v="urn:schemas-microsoft-com:vml"';
const WP = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

const vmlBox = (text: string, paraId: string) =>
  `<w:r><w:pict><v:shape style="width:100pt;height:40pt"><v:textbox><w:txbxContent>` +
  `<w:p w14:paraId="${paraId}"><w:r><w:t>${text}</w:t></w:r></w:p>` +
  `</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;

const altBox = (text: string, paraId: string) =>
  `<mc:AlternateContent ${MC}><mc:Choice Requires="wps">` +
  `<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="9" name="Box"/>` +
  `<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">` +
  `<wps:wsp><wps:spPr/><wps:txbx><w:txbxContent>` +
  `<w:p w14:paraId="${paraId}"><w:r><w:t>${text}</w:t></w:r></w:p>` +
  `</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>` +
  `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>` +
  `</mc:Choice><mc:Fallback>${vmlBox(text, paraId)}</mc:Fallback></mc:AlternateContent>`;

const textOf = (xml: string) => [...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('');
const countOf = (xml: string, word: string) => textOf(xml).split(word).length - 1;

async function docWithBox(where: 'body' | 'header' | 'footer' | 'footnote', kind: 'vml' | 'alt', outerText: string, boxText: string): Promise<{ doc: Document; holderId: string }> {
  const base = await Document.create({ markdown: 'Intro line.\n' });
  const introId = base.ast.sections[0]!.nodes[0]!.id;
  if (where === 'header' || where === 'footer') {
    await base.batch([{ action: 'headerFooter', operation: 'set', targetType: where, text: 'TEMP_PLACEHOLDER' }] as never);
  } else if (where === 'footnote') {
    await base.batch([{ action: 'footnote', anchor: introId, text: 'TEMP_PLACEHOLDER' }] as never);
  }
  const zip = new AdmZip(await base.toBuffer());
  const part = where === 'body' ? 'word/document.xml' : where === 'header' ? 'word/header1.xml' : where === 'footer' ? 'word/footer1.xml' : 'word/footnotes.xml';
  let xml = zip.readAsText(part);
  for (const [prefix, decl] of [['mc', MC], ['wps', WPS], ['v', V], ['wp', WP], ['a', A]] as const) {
    if (!xml.includes(`xmlns:${prefix}=`)) xml = xml.replace(/<(w:document|w:hdr|w:ftr|w:footnotes)\s/, `<$1 ${decl} `);
  }
  const boxXml = kind === 'vml' ? vmlBox(boxText, 'B0B0B0B1') : altBox(boxText, 'B0B0B0B2');
  const para = `<w:p w14:paraId="A0A0A0A1"><w:r><w:t xml:space="preserve">${outerText} </w:t></w:r>${boxXml}</w:p>`;
  if (where === 'body') {
    xml = xml.replace(/<w:p [^>]*>[\s\S]*?Intro line\.[\s\S]*?<\/w:p>/, para);
  } else {
    xml = xml.replace(/<w:p\b[^>]*>(?:(?!<w:p\b).)*?TEMP_PLACEHOLDER[\s\S]*?<\/w:p>/, para);
  }
  zip.updateFile(part, Buffer.from(xml, 'utf8'));
  const doc = await Document.open(zip.toBuffer());
  const holderId = where === 'body'
    ? doc.ast.sections[0]!.nodes[0]!.id
    : [...doc.parser.getHeaderFooterParagraphIds(), ...doc.parser.getNoteParagraphIds()]
        .find((entry) => entry.part === part)!.ids[0]!;
  return { doc, holderId };
}

const readPart = async (doc: Document, where: 'body' | 'header' | 'footer' | 'footnote'): Promise<string> => {
  const part = where === 'body' ? 'word/document.xml' : where === 'header' ? 'word/header1.xml' : where === 'footer' ? 'word/footer1.xml' : 'word/footnotes.xml';
  return new AdmZip(await doc.toBuffer()).readAsText(part);
};

describe('find and replace with text boxes', () => {
  it.each([
    ['body', 'vml', 2, 2],
    ['body', 'alt', 2, 3], // outer + Choice + Fallback in XML, reported as 2 occurrences
    ['header', 'vml', 2, 2],
    ['header', 'alt', 2, 3],
    ['footer', 'alt', 2, 3],
    ['footnote', 'vml', 2, 2],
  ] as const)('replaces everywhere in %s (%s box), plain', async (where, kind, expectedReported, expectedInXml) => {
    const { doc } = await docWithBox(where, kind, 'Acme outer', 'Acme box');
    const result = await doc.batch([{ action: 'replace', target: 'document', find: 'Acme', text: 'Globex', all: true }] as never);
    const xml = await readPart(doc, where);
    expect(countOf(xml, 'Acme')).toBe(0);
    expect(countOf(xml, 'Globex')).toBe(expectedInXml);
    expect(result.warnings.join(' ')).toMatch(new RegExp(`Replaced ${expectedReported} occurrences`));
    expect((await doc.validate()).valid).toBe(true);
  });

  it.each([
    ['body', 'vml', 2],
    ['body', 'alt', 3],
    ['header', 'vml', 2],
    ['header', 'alt', 3],
  ] as const)('replaces everywhere in %s (%s box), tracked', async (where, kind, expectedIns) => {
    const { doc } = await docWithBox(where, kind, 'Acme outer', 'Acme box');
    await doc.batch([{ action: 'replace', target: 'document', find: 'Acme', text: 'Globex', all: true, trackChanges: true }] as never);
    const xml = await readPart(doc, where);
    expect((xml.match(/<w:ins /g) ?? []).length).toBe(expectedIns);
    expect((xml.match(/<w:del /g) ?? []).length).toBe(expectedIns);
    const ids = [...xml.matchAll(/<w:(?:ins|del) w:id="(\d+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);
    expect((await doc.validate()).valid).toBe(true);
  });

  it.each([
    ['body', 'vml'],
    ['body', 'alt'],
    ['header', 'vml'],
    ['header', 'alt'],
  ] as const)('targeted replace on the holder paragraph in %s (%s box) leaves the box alone', async (where, kind) => {
    const { doc, holderId } = await docWithBox(where, kind, 'Acme outer', 'Acme box');
    await doc.batch([{ action: 'replace', target: holderId, find: 'Acme', text: 'Globex', all: true }] as never);
    const xml = await readPart(doc, where);
    expect(countOf(xml, 'Globex')).toBe(1);
    expect(countOf(xml, 'Acme')).toBe(kind === 'alt' ? 2 : 1);
    expect((await doc.validate()).valid).toBe(true);
  });

  it('keeps metadata.text reporting the full paragraph including box text', async () => {
    const { doc, holderId } = await docWithBox('body', 'vml', 'Acme outer', 'Acme box');
    const before = doc.ast.sections[0]!.nodes[0]!.metadata.text;
    expect(before).toContain('Acme outer');
    expect(before).toContain('Acme box');
    await doc.batch([{ action: 'replace', target: holderId, find: 'Acme', text: 'Globex', all: true }] as never);
    const after = doc.ast.sections[0]!.nodes[0]!.metadata.text;
    expect(after).toContain('Globex outer');
    expect(after).toContain('Acme box');
  });

  it('counts an AlternateContent box alone as one occurrence', async () => {
    const { doc } = await docWithBox('body', 'alt', 'Plain outer', 'Acme box');
    const result = await doc.batch([{ action: 'replace', target: 'document', find: 'Acme', text: 'Globex', all: false }] as never);
    const xml = await readPart(doc, 'body');
    expect(countOf(xml, 'Acme')).toBe(0);
    expect(countOf(xml, 'Globex')).toBe(2);
    expect(result.warnings.join(' ')).toMatch(/Replaced 1 occurrence/);
  });
});

describe('reading a text box that is written twice', () => {
  it('reads its words once, in inspect and in the dry-run preview', async () => {
    const { doc } = await docWithBox('body', 'alt', 'Outer', 'Boxed');
    expect(doc.ast.sections[0]!.nodes[0]!.metadata.text).toBe('Outer Boxed');
    expect((await doc.read()).toonText).not.toContain('BoxedBoxed');
    const dry = await doc.batch([{ action: 'replace', target: 'document', find: 'Boxed', text: 'Changed', all: true }] as never, { dryRun: true });
    expect(dry.preview).toEqual([expect.objectContaining({ before: 'Outer Boxed', after: 'Outer Changed' })]);
  });
});
