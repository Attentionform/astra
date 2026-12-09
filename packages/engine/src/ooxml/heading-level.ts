/**
 * The outline level of a paragraph, the way Word reads it for a table of contents: a level written on the paragraph
 * itself wins, then the style the paragraph uses, then the styles that one is based on. A built-in `heading N` style
 * counts as level N even when its definition does not repeat the level. Level 10 (`w:outlineLvl` 9) is body text.
 */
import type { StylesMap } from '../ast';

const child = (parent: Element | null | undefined, tag: string): Element | null => {
  if (!parent) return null;
  for (let node = parent.firstChild; node; node = node.nextSibling) {
    if (node.nodeType === 1 && (node as Element).tagName === tag) return node as Element;
  }
  return null;
};

/** `undefined` when no level is written; `null` for body text (level 10); otherwise 1 to 9. */
function writtenLevel(pPr: Element | null): number | null | undefined {
  const raw = child(pPr, 'w:outlineLvl')?.getAttribute('w:val');
  if (raw === null || raw === undefined) return undefined;
  const n = Number(raw);
  if (!Number.isInteger(n) || n < 0) return undefined;
  return n >= 9 ? null : n + 1;
}

/** `heading 3`, `Heading3` and `Heading 3` are level 3; the name of a built-in style is English in every language of Word. */
function builtInLevel(name: string | undefined, id: string): number | undefined {
  for (const text of [name, id]) {
    const m = /^heading\s*([1-9])$/i.exec((text ?? '').trim());
    if (m) return Number(m[1]);
  }
  return undefined;
}

export function paragraphOutlineLevel(paragraph: Element, styles: StylesMap | undefined): number | null {
  const pPr = child(paragraph, 'w:pPr');
  const direct = writtenLevel(pPr);
  if (direct !== undefined) return direct;
  const seen = new Set<string>();
  for (let id = child(pPr, 'w:pStyle')?.getAttribute('w:val') ?? null; id && !seen.has(id); ) {
    seen.add(id);
    const style = styles?.[id];
    const level = style ? writtenLevel(child(style.xml, 'w:pPr')) : undefined;
    if (level !== undefined) return level;
    const named = builtInLevel(style?.name, id);
    if (named !== undefined) return named;
    id = style ? child(style.xml, 'w:basedOn')?.getAttribute('w:val') ?? null : null;
  }
  return null;
}

/** The paragraph styles of a styles part, by style id, in the shape `paragraphOutlineLevel` reads. */
export function stylesFromDom(stylesDom: Document | null | undefined): StylesMap {
  const out: StylesMap = {};
  if (!stylesDom) return out;
  for (const style of Array.from(stylesDom.getElementsByTagName('w:style'))) {
    const id = style.getAttribute('w:styleId');
    if (!id) continue;
    // A style without w:type is a paragraph style (the schema default). Character, table and numbering styles are not read as paragraph styles.
    if ((style.getAttribute('w:type') || 'paragraph') !== 'paragraph') continue;
    out[id] = { name: child(style, 'w:name')?.getAttribute('w:val') ?? id, type: 'paragraph', xml: style };
  }
  return out;
}
