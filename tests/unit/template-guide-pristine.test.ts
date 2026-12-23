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
import { pristineHashes, readMadeLook, stampMadeLook } from '../../packages/engine/src/templates/pristine';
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

describe('a look that a document names', () => {
  const encoded = (look: unknown) => Buffer.from(JSON.stringify(look), 'utf8').toString('base64url');

  it('holds only the keys that a guide can set', () => {
    expect(readMadeLook(encoded({ colors: { accent: 'AABBCC' }, sizes: { h1: 30 }, bold: { h1: true } }))).not.toBeNull();
    for (const look of [{ colors: { other: 'AABBCC' } }, { sizes: { other: 12 } }, { bold: { other: true } }, { bold: true }]) {
      expect(readMadeLook(encoded(look)), JSON.stringify(look)).toBeNull();
    }
  });

  it('is not stamped when it could not be read back', () => {
    const zip = new AdmZip();
    const custom = '<property name="AstraTemplate"><vt:lpwstr>report@1</vt:lpwstr></property>';
    zip.addFile('docProps/custom.xml', Buffer.from(custom, 'utf8'));
    stampMadeLook(zip, { bodyFont: 'x'.repeat(200) });
    expect(zip.readAsText('docProps/custom.xml')).toBe(custom);
  });

  it('does not fill memory: what was measured long ago is measured again', () => {
    const first = pristineHashes('memo', LETTER, { bodySize: 21 });
    expect(pristineHashes('memo', LETTER, { bodySize: 21 })).toBe(first);
    for (let i = 0; i < 70; i++) pristineHashes('memo', LETTER, { bodySize: 100 + i });
    const again = pristineHashes('memo', LETTER, { bodySize: 21 });
    expect(again).toEqual(first);
    expect(again).not.toBe(first);
  }, 120_000);
});
