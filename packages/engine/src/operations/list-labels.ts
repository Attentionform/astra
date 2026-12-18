// The number that Word draws before a numbered paragraph ("3.1"), for the references and formats that repeat it as text.
import type { NumberingMap, StylesMap } from '../ast';

function child(el: Element | null | undefined, tag: string): Element | null {
  for (let c = el?.firstChild ?? null; c; c = c.nextSibling) if ((c as Element).tagName === tag) return c as Element;
  return null;
}
const value = (el: Element | null | undefined, tag: string): string | undefined => child(el, tag)?.getAttribute('w:val') ?? undefined;

/** The list and level of a paragraph, from its own properties or from its style chain. */
export function listOf(paragraph: Element, styles: StylesMap | undefined): { numId: string; level: number } | null {
  const pPr = child(paragraph, 'w:pPr');
  let numPr = child(pPr, 'w:numPr');
  let numId = value(numPr, 'w:numId');
  let level = value(numPr, 'w:ilvl');
  const seen = new Set<string>();
  for (let id = value(pPr, 'w:pStyle'); id && !seen.has(id); ) {
    seen.add(id);
    const style = styles?.[id]?.xml;
    if (!style) break;
    numPr = child(child(style, 'w:pPr'), 'w:numPr');
    numId ??= value(numPr, 'w:numId');
    level ??= value(numPr, 'w:ilvl');
    id = value(style, 'w:basedOn');
  }
  return numId && numId !== '0' ? { numId, level: Number(level ?? 0) } : null;
}

function inFormat(n: number, format: string): string {
  const roman = (): string => {
    let rest = n;
    let out = '';
    for (const [v, letters] of [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']] as const) {
      while (rest >= v) { out += letters; rest -= v; }
    }
    return out;
  };
  const letter = (): string => String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.floor((n - 1) / 26) + 1);
  if (format === 'lowerRoman') return roman();
  if (format === 'upperRoman') return roman().toUpperCase();
  if (format === 'lowerLetter') return letter();
  if (format === 'upperLetter') return letter().toUpperCase();
  return String(n);
}

/**
 * The label of every numbered paragraph under `body`, without the punctuation that ends it, as Word writes it in a cross-reference.
 * A bullet has none.
 */
export function listLabels(body: Element, numbering: NumberingMap | undefined, styles: StylesMap | undefined): Map<Element, string> {
  const labels = new Map<Element, string>();
  if (!numbering) return labels;
  const counters = new Map<string, number[]>();
  const restarted = new Set<string>();
  for (const paragraph of Array.from(body.getElementsByTagName('w:p'))) {
    const list = listOf(paragraph, styles);
    if (!list) continue;
    const num = numbering.concreteNum[list.numId];
    const abstractId = value(num, 'w:abstractNumId');
    const abstract = abstractId === undefined ? undefined : numbering.abstractNum[abstractId];
    if (!num || abstractId === undefined || !abstract) continue;
    const levels = Array.from(abstract.getElementsByTagName('w:lvl'));
    const levelOf = (i: number): Element | undefined => levels.find((l) => l.getAttribute('w:ilvl') === String(i));
    const override = (i: number): number | undefined => {
      const found = Array.from(num.getElementsByTagName('w:lvlOverride')).find((o) => o.getAttribute('w:ilvl') === String(i));
      const start = value(found, 'w:startOverride');
      return start === undefined ? undefined : Number(start);
    };
    const count = counters.get(abstractId) ?? [];
    counters.set(abstractId, count);
    // A list instance with a start override begins again the first time it is used.
    const key = `${list.numId}:${list.level}`;
    const start = override(list.level);
    if (start !== undefined && !restarted.has(key)) {
      restarted.add(key);
      count[list.level] = start - 1;
    }
    count[list.level] = (count[list.level] ?? Number(value(levelOf(list.level), 'w:start') ?? 1) - 1) + 1;
    count.length = list.level + 1;
    const level = levelOf(list.level);
    if (value(level, 'w:numFmt') === 'bullet') continue;
    const legal = !!child(level, 'w:isLgl');
    const text = (value(level, 'w:lvlText') ?? '').replace(/%([1-9])/g, (_, k: string) => {
      const i = Number(k) - 1;
      const n = count[i] ?? Number(value(levelOf(i), 'w:start') ?? 1);
      return inFormat(n, legal ? 'decimal' : value(levelOf(i), 'w:numFmt') ?? 'decimal');
    });
    labels.set(paragraph, text.replace(/[.):\s]+$/, ''));
  }
  return labels;
}
