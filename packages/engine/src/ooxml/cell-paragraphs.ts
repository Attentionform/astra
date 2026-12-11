/**
 * The paragraphs of a table cell, in reading order: the ones directly in the cell, and the ones inside a block content control (`w:sdt`) or
 * custom XML (`w:customXml`) in the cell, as Word forms write them. The paragraphs of a nested table are not the cell's own.
 */
export function cellParagraphs(tc: Element): Element[] {
  const out: Element[] = [];
  const walk = (parent: Element): void => {
    for (let child = parent.firstChild; child; child = child.nextSibling) {
      if (child.nodeType !== 1) continue;
      const el = child as Element;
      if (el.tagName === 'w:p') out.push(el);
      else if (el.tagName === 'w:customXml' || el.tagName === 'w:sdtContent') walk(el);
      else if (el.tagName === 'w:sdt') {
        for (let part = el.firstChild; part; part = part.nextSibling) {
          if (part.nodeType === 1 && (part as Element).tagName === 'w:sdtContent') walk(part as Element);
        }
      }
    }
  };
  walk(tc);
  return out;
}
