// The text of a paragraph as a reader of the document sees it, formulas included.
import { characterInTree, isRemoved } from './paragraph-text';
import { ommlToLatex } from './omml';

function inside(el: Element, tag: string): boolean {
  for (let n = el.parentNode; n; n = n.parentNode) if ((n as Element).tagName === tag) return true;
  return false;
}

/** True when a math run or text is deleted by a tracked change: inside a `w:del`, or a run whose properties carry a `w:del` mark. */
export function isDeletedMath(el: Element): boolean {
  if (isRemoved(el)) return true;
  for (let node: globalThis.Node | null = el; node && node.nodeType === 1; node = node.parentNode) {
    if ((node as Element).tagName !== 'm:r') continue;
    const rPr = Array.from(node.childNodes).find((c): c is Element => c.nodeType === 1 && (c as Element).tagName === 'w:rPr');
    if (rPr && Array.from(rPr.childNodes).some((c) => c.nodeType === 1 && (c as Element).tagName === 'w:del')) return true;
  }
  return false;
}

/** A formula with every run deleted: inside a deletion, or each of its runs marked. */
function isDeletedFormula(math: Element): boolean {
  if (isDeletedMath(math)) return true;
  const runs = Array.from(math.getElementsByTagName('m:r'));
  return runs.length > 0 && runs.every((run) => isDeletedMath(run));
}

/** The inline formulas of an element, each as `\\(latex\\)` with the number of characters that stand before it. */
export function inlineFormulas(element: Element): { at: number; text: string }[] {
  const formulas: { at: number; text: string }[] = [];
  let at = 0;
  const all = element.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const el = all[i] as Element;
    // The same content as `textWithMath` reads, so that a formula stands where its text does.
    if (el.tagName === 'mc:Fallback') {
      i += el.getElementsByTagName('*').length;
      continue;
    }
    const character = characterInTree(el);
    if (character && !inside(el, 'm:oMath')) at += character.length;
    else if (el.tagName === 'm:oMath' && !inside(el, 'm:oMathPara') && !isDeletedFormula(el)) {
      const latex = ommlToLatex(el) ?? Array.from(el.getElementsByTagName('m:t')).map((t) => t.textContent || '').join('');
      formulas.push({ at, text: `\\(${latex}\\)` });
    }
  }
  return formulas;
}

/**
 * The LaTeX of an element that holds only formulas, without the deleted ones: that of its one formula, else the characters of them all.
 * A block's text and the exports of an equation both read it here.
 */
export function formulaLatex(element: Element): string {
  const all = element.tagName === 'm:oMath' ? [element] : (Array.from(element.getElementsByTagName('m:oMath')) as Element[]);
  const maths = all.filter((math) => !isDeletedFormula(math));
  if (maths.length === 1) {
    const latex = ommlToLatex(maths[0]);
    if (latex !== null) return latex;
  }
  const from = all.length > 0 ? maths : [element];
  return from.flatMap((math) => Array.from(math.getElementsByTagName('m:t'))).map((t) => (t as Element).textContent || '').join('');
}

/** The text of an element with each inline formula as `\\(latex\\)`, in document order with the runs around it. */
export function textWithMath(element: Element): string {
  let text = '';
  const all = element.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const el = all[i] as Element;
    // The second copy of a text box is not read (see `visibleText`).
    if (el.tagName === 'mc:Fallback') {
      i += el.getElementsByTagName('*').length;
      continue;
    }
    const character = characterInTree(el);
    if (character && !inside(el, 'm:oMath')) text += character;
  }
  for (const formula of [...inlineFormulas(element)].reverse()) text = text.slice(0, formula.at) + formula.text + text.slice(formula.at);
  return text;
}
