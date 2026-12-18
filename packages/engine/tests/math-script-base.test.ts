import { describe, expect, it } from 'vitest';
import { latexToOmml } from '../src/latex-to-omml';

/** The text of what each script stands on, in order. */
function bases(latex: string): string[] {
  const xml = latexToOmml(latex);
  return Array.from(xml.matchAll(/<m:s(?:Sub|Sup|SubSup)><m:e>(.*?)<\/m:e>/g), (found) =>
    Array.from(found[1].matchAll(/<m:t[^>]*>([^<]*)<\/m:t>/g), (t) => t[1]).join(''));
}

// What Word takes as the base when it builds an equation from the same typed text.
describe('the base of a subscript or superscript', () => {
  it.each([
    ['[x_1,x_2]', ['x', 'x']],
    ['(x_1)', ['x']],
    ['2x^2', ['x']],
    ['mc^2', ['c']],
    ['xy_i', ['y']],
    ['10^2', ['10']],
    ['3.14^2', ['3.14']],
    ['1,000^2', ['1,000']],
    ['log_2 n', ['log']],
    ['xlog_2', ['g']],
    ['n!^2', ['n!']],
    ["x'^2", ["x'"]],
    ['f(x)^2', ['(x)']],
    ['[0,1]^n', ['[0,1]']],
    ['a+(b+(c))^2', ['(b+(c))']],
    ['(\\alpha + 1)^2', ['(α+1)']],
    ['a)^2', [')']],
    ['x=_i', ['=']],
    ['\\sum_i 2x^2', ['x']],
  ])('%s', (latex, expected) => {
    const found = bases(latex);
    expect(found.slice(found.length - expected.length)).toEqual(expected);
  });

  it('keeps the whole bracketed group when it holds a fraction', () => {
    const xml = latexToOmml('y(\\frac{a}{b}+1)^2');
    expect(xml).toMatch(/<m:sSup><m:e><m:r><m:t>\(<\/m:t><\/m:r><m:f>/);
    expect(xml).toMatch(/<m:t>y<\/m:t><\/m:r><m:sSup>/);
  });
});
