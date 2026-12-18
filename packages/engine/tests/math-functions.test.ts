/** A function name and its argument are Word's function object, so that `\log p` is not set as "logp". */
import { describe, it, expect } from 'vitest';
import { DOMImplementation, XMLSerializer } from '@xmldom/xmldom';
import { latexToOmmlElement, ommlToLatex, ommlToMathmlDisplay } from '../src/ooxml/omml';

const convert = (latex: string): { el: Element; xml: string } => {
  const doc = new DOMImplementation().createDocument(null, 'root') as unknown as Document;
  const el = latexToOmmlElement(doc, latex);
  return { el, xml: new XMLSerializer().serializeToString(el as never) };
};
/** The shape in short: `f(name)(argument)` for a function object, the text of a run, brackets around the rest. */
const shape = (el: Element): string => {
  if (el.tagName === 'm:t') return el.textContent ?? '';
  if (/Pr$/.test(el.tagName)) return '';
  const inner = Array.from(el.childNodes as unknown as ArrayLike<Element>).filter((n) => n.nodeType === 1).map(shape).join('');
  const names: Record<string, string> = { 'm:func': 'func', 'm:fName': 'name', 'm:e': 'e', 'm:sSub': 'sub', 'm:sSup': 'sup', 'm:sub': 'i', 'm:sup': 'i', 'm:f': 'frac', 'm:num': 'e', 'm:den': 'e' };
  return names[el.tagName] ? `${names[el.tagName]}{${inner}}` : inner;
};

const CASES: Array<[string, string]> = [
  ['\\log p', 'func{name{log}e{p}}'],
  ['\\log p_i + 1', 'func{name{log}e{sub{e{p}i{i}}}}+1'],
  ['\\log_2 n', 'func{name{sub{e{log}i{2}}}e{n}}'],
  ['\\log(n) + x', 'func{name{log}e{(n)}}+x'],
  ['\\max(a, b)', 'func{name{max}e{(a,b)}}'],
  ['\\log(f(x)) - 1', 'func{name{log}e{(f(x))}}−1'],
  ['\\sin 2x', 'func{name{sin}e{2x}}'],
  ['\\log{a+b}', 'func{name{log}e{a+b}}'],
  ['\\exp\\frac{1}{2}', 'func{name{exp}e{frac{e{1}e{2}}}}'],
  ['\\log\\log n', 'func{name{log}e{func{name{log}e{n}}}}'],
  ['\\operatorname{softmax}(z)', 'func{name{softmax}e{(z)}}'],
  ['\\sum_i \\log p_i', 'sub{e{∑}i{i}}func{name{log}e{sub{e{p}i{i}}}}'],
  ['{\\lim}_x y', 'sub{e{lim}i{x}}y'],
  ['\\max = \\min', 'max=min'],
  ['a + \\log', 'a+log'],
  ['\\log(x', 'log(x'],
];

describe('function names', () => {
  it.each(CASES)('%s', (latex, expected) => {
    const { el } = convert(latex);
    expect(shape(el).replaceAll('-', '−')).toBe(expected);
  });

  it.each(CASES)('%s reads back from its own LaTeX', (latex) => {
    const { el, xml } = convert(latex);
    const back = ommlToLatex(el);
    expect(back).not.toBeNull();
    expect(convert(back as string).xml).toBe(xml);
  });

  it('reads a function object that Word wrote, and exports it as MathML', () => {
    const { el } = convert('\\sin x');
    for (const lit of Array.from(el.getElementsByTagName('m:lit'))) lit.parentNode?.removeChild(lit);
    expect(ommlToLatex(el)).toBe('\\sin{x}');
    const doc = el.ownerDocument as Document;
    const paragraph = doc.createElement('w:p');
    paragraph.appendChild(el);
    expect(ommlToMathmlDisplay(paragraph)).toContain('<mo>&#x2061;</mo>');
  });
});

describe('a bracket after what a function is of', () => {
  it.each(['O(n\\log n)', '(n\\log n)', 'f(\\sin x)+1', '(\\log n,\\log m)'])('%s is read back without braces', async (latex) => {
    const { Document } = await import('../src/index');
    const doc = await Document.create();
    await doc.compose(`x \\(${latex}\\) y`);
    expect(await doc.toMarkdown()).toContain(`\\(${latex}\\)`);
  });
});
