import { createWordElement } from '../ooxml/ns';

const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';
/** The font and the two marks that Word gives its own check box controls. */
const BOX_FONT = 'MS Gothic';
const BOX = { unchecked: '2610', checked: '2612' } as const;

/**
 * Puts a Word check box content control, and a tab after it, at the start of a paragraph. A person ticks it with a click in Word; other
 * programs show the mark that the control holds.
 */
export function prependCheckbox(paragraph: Element, checked: boolean): void {
  const doc = paragraph.ownerDocument as Document;
  const w14 = (name: string, value: string, font?: string): Element => {
    const el = doc.createElementNS(W14_NS, `w14:${name}`);
    el.setAttributeNS(W14_NS, 'w14:val', value);
    if (font !== undefined) el.setAttributeNS(W14_NS, 'w14:font', font);
    return el;
  };
  const make = (tag: string, children: Element[] = []): Element => {
    const el = createWordElement(doc, tag);
    for (const child of children) el.appendChild(child);
    return el;
  };

  const box = doc.createElementNS(W14_NS, 'w14:checkbox');
  box.appendChild(w14('checked', checked ? '1' : '0'));
  box.appendChild(w14('checkedState', BOX.checked, BOX_FONT));
  box.appendChild(w14('uncheckedState', BOX.unchecked, BOX_FONT));
  const fonts = make('w:rFonts');
  for (const name of ['w:ascii', 'w:eastAsia', 'w:hAnsi']) fonts.setAttribute(name, BOX_FONT);
  const mark = make('w:t');
  mark.textContent = String.fromCodePoint(parseInt(checked ? BOX.checked : BOX.unchecked, 16));
  const control = make('w:sdt', [make('w:sdtPr', [box]), make('w:sdtContent', [make('w:r', [make('w:rPr', [fonts]), mark])])]);

  const first = Array.from(paragraph.childNodes).find((n) => n.nodeType === 1 && (n as Element).tagName !== 'w:pPr') ?? null;
  paragraph.insertBefore(control, first);
  paragraph.insertBefore(make('w:r', [make('w:tab')]), first);
}
