/**
 * The LaTeX that real papers use: math alphabets, bold and upright letters, norms, braces over and under, binomials, aligned lines, cases,
 * delimited matrices and deep nesting. Every formula must also read back to the same structure.
 */
import { describe, it, expect } from 'vitest';
import { validateBuffer } from '@attentionform/ooxml-validator';
import { DOMParser } from '../src/ooxml/dom-parser';
import { XMLSerializer } from '@xmldom/xmldom';
import { latexToOmmlElement, ommlToLatex } from '../src/ooxml/omml';
import { DocxParser } from '../src/parser';
import { OperationEngine } from '../src/operation-engine';

const NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const doc = () => new DOMParser().parseFromString(`<r xmlns:m="${NS}"/>`, 'application/xml') as unknown as Document;
const xml = (latex: string): string => new XMLSerializer().serializeToString(latexToOmmlElement(doc(), latex) as never).replace(/ xmlns:\w+="[^"]*"/g, '');
const text = (latex: string): string => (xml(latex).match(/<m:t[^>]*>[^<]*<\/m:t>/g) ?? []).map((t) => t.replace(/<[^>]*>/g, '')).join('');

const POSITIONAL = 'PE_{(pos,2i)} = \\sin\\left(\\frac{pos}{10000^{2i/d_{\\mathrm{model}}}}\\right)';

/** Formulas of the two papers and of each construct. */
const FORMULAS = [
  '\\mathbb{R}^{d_k}', '\\mathbb{RN}', '\\mathcal{L}(\\theta)', '\\mathscr{F}', '\\mathfrak{g}', '\\mathbf{x}_i', '\\boldsymbol{\\theta}', '\\mathrm{model}', '\\mathsf{T}',
  '\\mathbf{W_i x}', '\\vert x \\vert', '\\lvert x + y \\rvert', '\\| v \\|', '\\lVert v \\rVert', '\\left\\| v \\right\\|', 'a \\Vert b', 'p(x \\vert y)',
  '\\langle u, v \\rangle', '\\lfloor x/2 \\rfloor', '\\left\\lceil x \\right\\rceil',
  '\\underbrace{a+b}_{n}', '\\overbrace{a+b}^{n}', '\\underbrace{x}', '\\stackrel{d}{=}', '\\overset{a}{b}', '\\underset{x}{y}', '\\overline{x+y}', '\\underline{z}',
  '\\binom{n}{k}', '\\dfrac{1}{2} + \\tfrac{1}{3}',
  '\\begin{aligned} a &= b + c \\\\ d &= e \\end{aligned}', '\\begin{gathered} a = b \\\\ c = d \\end{gathered}',
  'f(x) = \\begin{cases} 1 & x > 0 \\\\ 0 & \\text{otherwise} \\end{cases}',
  '\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}', '\\begin{bmatrix} a \\\\ b \\end{bmatrix}', '\\begin{Bmatrix} a \\end{Bmatrix}', '\\begin{vmatrix} a \\end{vmatrix}', '\\begin{Vmatrix} a \\end{Vmatrix}',
  '\\begin{array}{lr} a & b \\end{array}',
  POSITIONAL,
  '\\mathrm{FFN}(x) = \\max(0, x W_1 + b_1) W_2 + b_2',
  '\\mathrm{MultiHead}(Q,K,V) = \\mathrm{Concat}(\\mathrm{head}_1, \\ldots, \\mathrm{head}_h) W^O',
  'lrate = d_{\\mathrm{model}}^{-0.5} \\cdot \\min(step^{-0.5}, step \\cdot warmup\\_steps^{-1.5})',
  '\\mathbb{E}_{x \\sim p}\\left[-\\log_2 q_\\theta(x)\\right]',
  '\\frac{a}{\\frac{b}{\\frac{c}{\\frac{d}{\\frac{e}{\\frac{f}{\\frac{g}{\\frac{h}{i}}}}}}}}',
  'x^𝒜 + y',
];

describe('formulas of real papers', () => {
  it.each(FORMULAS)('%s converts and reads back to the same structure', (latex) => {
    const first = xml(latex);
    const back = ommlToLatex(latexToOmmlElement(doc(), latex));
    expect(back).not.toBeNull();
    expect(xml(back!)).toBe(first);
  });

  it('writes the letters of the math alphabets', () => {
    expect(text('\\mathbb{RNZ}')).toBe('ℝℕℤ');
    expect(text('\\mathcal{LB}')).toBe('ℒℬ');
    expect(text('\\mathscr{A}')).toBe('𝒜');
    expect(text('\\mathfrak{Hg}')).toBe('ℌ𝔤');
    expect(text('\\mathbb{1}')).toBe('𝟙');
  });

  it('marks bold, bold italic and upright letters', () => {
    expect(xml('\\mathbf{x}')).toContain('<m:sty m:val="b"/>');
    expect(xml('\\boldsymbol{\\theta}')).toContain('<m:sty m:val="bi"/>');
    expect(xml('\\mathrm{model}')).toContain('<m:sty m:val="p"/>');
    expect(xml('\\mathit{a}')).not.toContain('m:sty');
  });

  it('sets the names of functions upright', () => {
    for (const latex of ['\\sin x', '\\log_2 x', '\\operatorname{softmax}(x)']) expect(xml(latex), latex).toContain('<m:lit/><m:sty m:val="p"/>');
  });

  it('writes a script of more than one character in braces', () => {
    expect(ommlToLatex(latexToOmmlElement(doc(), 'PE_{(pos,2i)} = x^{10} + y_1'))).toBe('PE_{(pos,2i)}={x}^{10}+y_1');
  });

  it('writes a command with an argument in braces as a script', () => {
    expect(ommlToLatex(latexToOmmlElement(doc(), 'd_{\\mathrm{model}}^{\\mathbb{R}}'))).toBe('d_{\\mathrm{model}}^{\\mathbb{R}}');
  });

  it('keeps the delimiters of a delimited matrix', () => {
    expect(xml('\\begin{pmatrix} a \\end{pmatrix}')).toMatch(/<m:begChr m:val="\("\/><m:endChr m:val="\)"\/>.*<m:m>/);
    expect(xml('\\begin{cases} a & b \\end{cases}')).toMatch(/<m:begChr m:val="\{"\/><m:endChr m:val=""\/>/);
  });

  it('names what it cannot convert, also nested far too deep', () => {
    const deep = '{'.repeat(60) + 'x' + '}'.repeat(60);
    expect(() => xml(deep)).toThrow(/nesting/);
    expect(() => xml('\\mathbb{\\frac{}{}}')).toThrow();
  });

  it('every formula is valid in a document', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const engine = new OperationEngine(await parser.getAST(), parser);
    const result = await engine.executeBatch({ operations: FORMULAS.map((latex) => ({ action: 'equation', operation: 'insert', anchor: 'end', latex, mode: 'latex' })) as never });
    expect(result.success, JSON.stringify(result.errors).slice(0, 600)).toBe(true);
    expect((await validateBuffer(parser.rezip())).errors).toEqual([]);
  });
});
