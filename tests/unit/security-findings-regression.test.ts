import { describe, it, expect } from 'vitest';
import { DocxParser } from '@attentionform/astra-engine';
import { searchDocument } from '../../packages/engine/src/search';
import { decodeXmlPart } from '../../packages/engine/src/ooxml/part-text';
import { makeDocx } from '../helpers/make-docx';

describe('security finding regressions', () => {
  it('decodes BOM-less UTF-16 XML beginning with an element', () => {
    const xml = '<w:document xmlns:w="urn:w"/>';
    expect(decodeXmlPart(Buffer.from(xml, 'utf16le'))).toBe(xml);
  });

  it('keeps an ordinary regex search alive when another regex times out', async () => {
    const xml = `<w:p><w:r><w:t>${'a'.repeat(30_000)}! needle</w:t></w:r></w:p>`;
    const parser = new DocxParser(makeDocx({ body: xml }));
    const ast = await parser.getAST();
    const runaway = searchDocument(parser, ast, '(a+)+$', { regex: true, timeoutMs: 100 });
    const ordinary = searchDocument(parser, ast, 'needle', { regex: true, timeoutMs: 2_000 });
    await expect(runaway).rejects.toMatchObject({ code: 'E_QUOTA' });
    await expect(ordinary).resolves.toMatchObject({ total: 1 });
  });
});
