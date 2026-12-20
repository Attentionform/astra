// The checks that keep markup that reaches other files out of a document apply to every way content gets in.
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { decodeImageBytes } from '../../packages/engine/src/operations/image-file';
import { Document } from '../../packages/engine/src/index';
import { DocxParser } from '../../packages/engine/src/parser';

const svg = (inner: string) => Buffer.from(`<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10">${inner}</svg>`);

describe('an SVG put in by a batch', () => {
  it('is refused with a script, an event attribute or an include, as one composed from Markdown is', () => {
    for (const inner of ['<script>1</script>', '<rect onload="x()"/>', '<xi:include xmlns:xi="http://www.w3.org/2001/XInclude" href="file:///etc/passwd"/>']) {
      expect(() => decodeImageBytes(svg(inner)), inner).toThrow();
    }
    expect(decodeImageBytes(svg('<rect width="1" height="1"/>')).ext).toBe('svg');
  });
});

describe('a part named in capitals', () => {
  it('is checked like any other XML part', async () => {
    const doc = await Document.create({ markdown: 'x\n' });
    const zip = new AdmZip(Buffer.from(await doc.toBuffer()));
    await doc.close();
    zip.addFile('word/EXTRA.XML', Buffer.from('<?xml version="1.0"?><!DOCTYPE a [<!ENTITY e SYSTEM "file:///etc/passwd">]><a>&e;</a>'));
    expect(() => new DocxParser(zip.toBuffer())).toThrow(/EXTRA\.XML/);
  });
});
