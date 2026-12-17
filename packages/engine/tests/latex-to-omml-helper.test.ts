/** `latexToOmml`: the Word math of one formula, without a document. */
import { describe, it, expect } from 'vitest';
import { latexToOmml, Document } from '../src';

describe('latexToOmml', () => {
  it('returns an m:oMath that can be put into a document', async () => {
    const omml = latexToOmml('\\frac{a}{b}');
    expect(omml).toMatch(/^<m:oMath xmlns:m="[^"]+"/);
    expect(omml).toContain('<m:f>');
    const document = await Document.create({ markdown: 'x' });
    await document.batch([{ action: 'insert', type: 'xml', anchor: 'end', position: 'after', xml: `<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${omml}</w:p>` }]);
    expect(await document.toMarkdown()).toContain('\\frac{a}{b}');
  });

  it('wraps a display formula in m:oMathPara', () => {
    expect(latexToOmml('x^2', { display: true })).toMatch(/^<m:oMathPara [^>]*>[\s\S]*<m:oMath[ >]/);
  });

  it('throws E_VALIDATION naming what it cannot convert', () => {
    expect(() => latexToOmml('\\oint x')).toThrow(/E_VALIDATION.*oint/s);
    expect(() => latexToOmml('')).toThrow(/E_VALIDATION/);
  });
});
