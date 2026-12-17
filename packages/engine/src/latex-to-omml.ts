// A formula as Word math, with no document: for code that writes OOXML of its own.
import { XMLSerializer } from '@xmldom/xmldom';
import { DOMParser } from './ooxml/dom-parser';
import { latexToOmmlElement as toElement } from './ooxml/omml';
import { assertSafeLatex } from './operations/equation';

const MATH_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';

export interface LatexToOmmlOptions {
  /** Wrap the formula in `m:oMathPara`, for a formula on a line of its own. Without it the result is an inline `m:oMath`. */
  display?: boolean;
}

/**
 * The OMML of a LaTeX formula, as XML text: the same conversion that the `equation` operation and Markdown use.
 * Throws `E_VALIDATION` for LaTeX with no Word form, naming the construct.
 */
export function latexToOmml(latex: string, options: LatexToOmmlOptions = {}): string {
  if (typeof latex !== 'string' || latex.trim() === '' || latex.length > 50_000) {
    throw new Error('E_VALIDATION: latexToOmml needs a formula of 1 to 50,000 characters. Remedy: pass the LaTeX, without $ signs.');
  }
  assertSafeLatex(latex);
  const root = options.display ? 'm:oMathPara' : 'm:oMath';
  const doc = new DOMParser().parseFromString(`<${root} xmlns:m="${MATH_NS}"/>`, 'application/xml') as unknown as Document;
  const math = toElement(doc, latex);
  const top = doc.documentElement;
  if (options.display) top.appendChild(math);
  else while (math.firstChild) top.appendChild(math.firstChild);
  return new XMLSerializer().serializeToString(top as never);
}
