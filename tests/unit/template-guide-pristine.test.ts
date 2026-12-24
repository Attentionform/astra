/** A guide applied when a document is made from a template is not an edit by the user: the first compose replaces the sample body. */
import { describe, it, expect, afterAll } from 'vitest';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';
import { TEMPLATE_NAMES } from '../../packages/engine/src/index';
import AdmZip from 'adm-zip';
import { DOMParser } from '@xmldom/xmldom';
import { DocxParser, composeDocument, resolveStyleGuide } from '../../packages/engine/src/internal';
import { pristineHashes } from '../../packages/engine/src/templates/pristine';
import { BUNDLED_GUIDE_SOURCES } from '../../packages/engine/src/style-guide/bundled-guides.generated';
import { parseStyleGuide } from '../../packages/engine/src/style-guide/parser';
import { LETTER } from '../../packages/engine/src/templates/lib';
import { findRegion, hashNodes } from '../../packages/engine/src/compose/template-canonical';

const dir = mkdtempSync(join(tmpdir(), 'astra-guide-'));
afterAll(() => rmSync(dir, { recursive: true, force: true }));
type Result = { result: Record<string, unknown> };
let n = 0;

async function compose(template: string, styleGuide: string, before?: (kit: ReturnType<typeof createAgentToolkit>, sessionId: string) => Promise<unknown>): Promise<string[]> {
  const kit = createAgentToolkit({ roots: [dir], profile: 'full' });
  const made = (await kit.call('new_document', { outPath: `g${n++}.docx`, template, styleGuide })) as Result;
  const sessionId = made.result.sessionId as string;
  await before?.(kit, sessionId);
  const out = (await kit.call('compose_document', { sessionId, markdown: '# Heading here\n\nWords.\n' })) as Result;
  await kit.closeAll();
  return (out.result.warnings as string[] | undefined) ?? [];
}

describe.each(['corporate', 'legal', 'technical', 'default'])('a template with the %s guide', (guide) => {
  it.each(TEMPLATE_NAMES.filter((name) => name !== 'blank'))('%s: the sample body is replaced', async (template) => {
    expect((await compose(template, guide)).filter((w) => w.includes('TEMPLATE_REGION_EDITED'))).toEqual([]);
  });
});

describe('a template with a guide that the user then edits', () => {
  it('keeps the body', async () => {
    const warnings = await compose('technical-spec', 'corporate', async (kit, sessionId) => {
      const found = (await kit.call('search_content', { sessionId, query: 'the' })) as Result;
      const id = (found.result.matches as { id: string }[])[0].id;
      await kit.call('execute_batch', { sessionId, operations: [{ action: 'replace', target: id, text: 'My own words.' }] });
    });
    expect(warnings.join(' ')).toContain('TEMPLATE_REGION_EDITED');
  });
});

describe('a document that describes its own sample body', () => {
  it('is not believed: a body that the engine did not make is kept', async () => {
    const zip = new AdmZip(DocxParser.createNewDocument('memo').rezip());
    const xml = zip.readAsText('word/document.xml');
    const region = (source: string) => findRegion(new DOMParser().parseFromString(source, 'text/xml').getElementsByTagName('w:body')[0] as never)!;
    const word = region(xml).nodes.map((n) => n.textContent ?? '').join(' ').match(/[A-Za-z]{4,}/)![0];
    const edited = xml.replace(new RegExp(`(<w:t[^>]*>[^<]*)${word}`, 'g'), '$1mine');
    expect(edited).not.toBe(xml);
    zip.updateFile('word/document.xml', Buffer.from(edited));
    const claim = `:h=${hashNodes(region(edited).nodes)},-,-`;
    zip.updateFile('docProps/custom.xml', Buffer.from(zip.readAsText('docProps/custom.xml').replace(/(memo@\d+)/, `$1${claim}`)));
    const out = await composeDocument(new DocxParser(zip.toBuffer()), '# Heading here\n\nWords.\n', {});
    expect(out.warnings.join(' ')).not.toContain('replaced');
    expect(out.sampleBody).not.toBe('replaced');
  });
});

describe('a template made with a guide that has a logo', () => {
  const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhWpKIQAAAABJRU5ErkJggg==';
  it.each(TEMPLATE_NAMES.filter((name) => name !== 'blank'))('%s: the sample body is replaced', async (template) => {
    const guide = { ...resolveStyleGuide('corporate').config, brand: { logoData: png, logoInHeader: true } };
    const out = await composeDocument(new DocxParser(DocxParser.createNewDocument(template, { guide }).rezip()), '# Heading here\n\nWords.\n', {});
    expect(out.sampleBody).toBe('replaced');
  });
});

describe('a guide of your own', () => {
  // Every colour and font changed, so that whatever a guide can draw into a sample body is drawn.
  const source = BUNDLED_GUIDE_SOURCES['corporate']!.replace(/#[0-9A-Fa-f]{6}/g, '#336699').replace(/(font[^\n:]*:\s*)[^\n]+/gi, '$1Courier New');
  const own = parseStyleGuide(source).config;
  const markdown = '# Heading here\n\nWords.\n';

  it.each(TEMPLATE_NAMES.filter((name) => name !== 'blank'))('%s: the sample body is replaced, with or without naming the guide again', async (template) => {
    for (const options of [{}, { styleGuide: own }]) {
      const parser = new DocxParser(DocxParser.createNewDocument(template, { guide: own }).rezip());
      expect((await composeDocument(parser, markdown, options)).sampleBody).toBe('replaced');
    }
  });

  it('keeps a sample body whose shading colour was changed', async () => {
    const zip = new AdmZip(DocxParser.createNewDocument('technical-spec').rezip());
    const xml = zip.readAsText('word/document.xml');
    const changed = xml.replace(/w:fill="F2F4F7"/, 'w:fill="FF0000"');
    expect(changed).not.toBe(xml);
    zip.updateFile('word/document.xml', Buffer.from(changed));
    expect((await composeDocument(new DocxParser(zip.toBuffer()), markdown, {})).sampleBody).not.toBe('replaced');
  });

  it('keeps a sample body to which shading was added', async () => {
    const zip = new AdmZip(DocxParser.createNewDocument('memo').rezip());
    const xml = zip.readAsText('word/document.xml');
    const start = xml.indexOf('w:name="astra_body_start"');
    const shaded = xml.slice(0, start) + xml.slice(start).replace('<w:pPr>', '<w:pPr><w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>');
    expect(shaded).not.toBe(xml);
    zip.updateFile('word/document.xml', Buffer.from(shaded));
    expect((await composeDocument(new DocxParser(zip.toBuffer()), markdown, {})).sampleBody).not.toBe('replaced');
  });
});

describe('the measured templates', () => {
  it('do not fill memory: what was measured long ago is measured again', () => {
    const first = pristineHashes('memo', LETTER);
    expect(pristineHashes('memo', LETTER)).toBe(first);
    for (let i = 0; i < 70; i++) pristineHashes('memo', { ...LETTER, left: 1000 + i });
    const again = pristineHashes('memo', LETTER);
    expect(again).toEqual(first);
    expect(again).not.toBe(first);
  }, 120_000);
});
