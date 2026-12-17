/**
 * '[' and ']' are characters, and a '|' with no partner is one too, as in TeX.
 */
import { describe, it, expect } from 'vitest';
import { DOMParser } from '@xmldom/xmldom';
import { latexToOmmlElement, ommlToLatex } from '../src/ooxml/omml';

const doc = () => new DOMParser().parseFromString('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"/>', 'text/xml') as unknown as Document;
const convert = (latex: string) => latexToOmmlElement(doc(), latex);
const text = (el: Element) => Array.from(el.getElementsByTagName('m:t')).map((t) => t.textContent).join('');
const delimiters = (el: Element) => Array.from(el.getElementsByTagName('m:begChr')).map((d) => d.getAttribute('m:val'));

describe('brackets and bars in math', () => {
  it.each([
    ['X = [x]', 'X=[x]'],
    ['z \\in [0, 255]', 'z∈[0,255]'],
    ['[x_1, x_2, \\dots, x_n]', null],
    ['(a, b]', '(a,b]'],
    ['[a, b)', '[a,b)'],
    ['x]', 'x]'],
  ])('reads %s', (latex, shown) => {
    const math = convert(latex);
    if (shown) expect(text(math)).toBe(shown);
    expect(delimiters(math)).toEqual([]);
  });

  it.each([
    'p(x|y)', 'f(\\omega_{i+1} | \\omega_{1:i})', '\\{a | b\\}', 'f(x)|_{x=0}', 'P(A|B)P(B|C)', 'E[X|Y]', 'a_{i|j}', 'x^|',
  ])('keeps the lone bar of %s as a character', (latex) => {
    const math = convert(latex);
    expect(text(math)).toContain('|');
    expect(delimiters(math)).not.toContain('|');
  });

  it.each(['|x|', '|f(x)| + |y|', '|x_i - y_i|', 'P(|X| > t)', '\\{x : |x| < 1\\}', '|[a, b]|'])('still reads the pair of %s as a delimiter', (latex) => {
    expect(delimiters(convert(latex))).toContain('|');
  });

  /** The runs that hold a bar or a square bracket, as [text, written literally]. */
  const marks = (math: Element) => Array.from(math.getElementsByTagName('m:r'))
    .map((r): [string, boolean] => [r.textContent ?? '', r.getElementsByTagName('m:lit').length > 0])
    .filter(([run]) => /[|[\]]/.test(run));

  it.each(['p(x|y)', 'x]', '(a, b]', '\\{a|b\\}', 'f(x)|_{x=0}', '[x_1, x_2]'])('writes the lone delimiters of %s literally, as LibreOffice needs', (latex) => {
    const found = marks(convert(latex));
    expect(found.length).toBeGreaterThan(0);
    for (const [run, literal] of found) expect([run.length, literal]).toEqual([1, true]);
  });

  it.each(['[0, 1]', 'X = [x]'])('leaves the pair of %s in one run', (latex) => {
    expect(marks(convert(latex)).map(([, literal]) => literal)).toEqual([false]);
  });

  it('takes a bracketed group as one operand', () => {
    const math = convert('x_[0]');
    expect(math.getElementsByTagName('m:sub')[0].textContent).toBe('[0]');
  });

  it.each(['[0, 1]', 'p(x|y)', '|x| + [y]', 'P(A|B)P(B|C)', '\\sqrt[n]{[x]}', 'f(x)|_{x=0}'])('%s survives the way back to LaTeX', (latex) => {
    const math = convert(latex);
    const back = ommlToLatex(math);
    expect(back).not.toBeNull();
    expect(text(convert(back!))).toBe(text(math));
    expect(delimiters(convert(back!))).toEqual(delimiters(math));
  });
});
