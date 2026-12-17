// The text of a paragraph as a reader of the document sees it, formulas included.
import { characterInTree } from './paragraph-text';
import { ommlToLatex } from './omml';

function inside(el: Element, tag: string): boolean {
  for (let n = el.parentNode; n; n = n.parentNode) if ((n as Element).tagName === tag) return true;
  return false;
}

/** The text of an element with each inline formula as `\\(latex\\)`, in document order with the runs around it. */
export function textWithMath(element: Element): string {
  let text = '';
  const all = element.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const el = all[i] as Element;
    const character = characterInTree(el);
    if (character && !inside(el, 'm:oMath')) text += character;
    else if (el.tagName === 'm:oMath' && !inside(el, 'm:oMathPara')) {
      const latex = ommlToLatex(el) ?? Array.from(el.getElementsByTagName('m:t')).map((t) => t.textContent || '').join('');
      text += `\\(${latex}\\)`;
    }
  }
  return text;
}
