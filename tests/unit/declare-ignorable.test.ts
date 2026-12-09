import { describe, it, expect } from 'vitest';
import { declareIgnorableExtensions } from '../../packages/engine/src/ooxml/preserve';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';

describe('review: declareIgnorableExtensions', () => {
  it('adds an extension that an element uses to the root', () => {
    const out = declareIgnorableExtensions(`<w:document ${W}><w:body><w:p w14:paraId="1A2B3C4D"/></w:body></w:document>`);
    expect(out).toMatch(/<w:document [^>]*xmlns:w14=/);
    expect(out).toMatch(/mc:Ignorable="w14"/);
  });

  it('reads a single-quoted mc:Ignorable and does not add a second attribute', () => {
    const xml = `<w:document ${W} ${W14} xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006' mc:Ignorable='w14'><w:body><w:p w14:paraId="1A2B3C4D"/></w:body></w:document>`;
    expect(declareIgnorableExtensions(xml)).toBe(xml);
    const grow = `<w:document ${W} xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" ${W14} xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006' mc:Ignorable='w14'><w:body><w15:x/></w:body></w:document>`;
    const out = declareIgnorableExtensions(grow);
    expect((out.match(/mc:Ignorable/g) ?? []).length).toBe(1);
    expect(out).toMatch(/mc:Ignorable="w14 w15"/);
  });

  it('ignores a prefix that only appears in text, a comment, CDATA or an attribute value', () => {
    const xml = `<w:document ${W}><!-- <w14:foo/> --><w:body><w:p><w:r><w:t>see w14:paraId and <![CDATA[<w15:x/>]]> or w16:se</w:t></w:r></w:p><w:p w:rsidR="w14:x"/></w:body></w:document>`;
    expect(declareIgnorableExtensions(xml)).toBe(xml);
  });

  it('does not take a start tag inside a comment for the root', () => {
    const xml = `<?xml version="1.0"?><!-- <w:fake a="b"> --><w:document ${W}><w:body><w:p w14:paraId="1"/></w:body></w:document>`;
    const out = declareIgnorableExtensions(xml);
    expect(out).toMatch(/<w:document [^>]*mc:Ignorable="w14"/);
    expect(out).toContain('<!-- <w:fake a="b"> -->');
  });
});
