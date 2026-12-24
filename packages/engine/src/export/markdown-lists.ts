/** How the Markdown export writes list items: their level, their number, task boxes and the paragraphs that sit under an item. */
import { listProperties } from './markdown';
import type { DocumentAST } from '../ast';
import { NumberingManipulator } from '../manipulators/numbering';
import { CODE_BLOCK_BASE_INDENT } from '../compose/constants';

/** One paragraph that belongs to a list. */
export interface ListLine {
  /** What goes before the text: the indent of the level and the marker. */
  prefix: string;
  /** The text of a task item starts with the mark of its box, which the marker replaces. */
  dropMark: boolean;
}

const INDENT = '    ';
const LEVELS = 9;

function child(el: Element | undefined, tag: string): Element | undefined {
  for (let node = el?.firstChild; node; node = node.nextSibling) {
    if (node.nodeType === 1 && (node as Element).tagName === tag) return node as Element;
  }
  return undefined;
}

const attr = (el: Element | undefined, name = 'w:val'): string | undefined => el?.getAttribute(name) || undefined;

/**
 * Follows the lists of a document in reading order. Markdown cannot say "one level below nothing", so an item is written at most one
 * level below the item before it.
 */
export class MarkdownLists {
  private depth = -1;
  private kind: 'bullet' | 'numbered' = 'bullet';
  private readonly counts = new Map<string, number>();
  private readonly numbering: NumberingManipulator;

  constructor(private readonly ast: DocumentAST) {
    this.numbering = new NumberingManipulator(ast);
  }

  /** The paragraph is not part of a list. */
  end(): void {
    this.depth = -1;
  }

  /** A numbered or bulleted item. `ordered` says which of the two the export takes it for. */
  item(paragraph: Element | undefined, ordered: boolean): ListLine {
    const numPr = paragraph ? listProperties(paragraph, this.ast) : undefined;
    const level = Number(attr(child(numPr, 'w:ilvl')) ?? 0) || 0;
    const marker = ordered ? `${this.count(attr(child(numPr, 'w:numId')) ?? '', level)}.` : '-';
    return { prefix: `${this.indent(level)}${marker} `, dropMark: false };
  }

  /** True when the paragraph starts with a check box control. */
  isTask(paragraph: Element | undefined): boolean {
    return this.box(paragraph) !== undefined;
  }

  private box(paragraph: Element | undefined): Element | undefined {
    let first: Element | undefined;
    for (let node = paragraph?.firstChild; node && !first; node = node.nextSibling) {
      if (node.nodeType === 1 && (node as Element).tagName !== 'w:pPr') first = node as Element;
    }
    return first?.tagName === 'w:sdt' ? first.getElementsByTagName('w14:checkbox')[0] : undefined;
  }

  /** A paragraph that starts with a check box control is a task item. */
  task(paragraph: Element | undefined): ListLine | null {
    const box = this.box(paragraph);
    if (!box) return null;
    const ticked = attr(box.getElementsByTagName('w14:checked')[0], 'w14:val') ?? '0';
    const left = Number(attr(child(child(paragraph, 'w:pPr'), 'w:ind'), 'w:left') ?? NaN);
    const found = Array.from({ length: LEVELS }, (_, i) => i).find((i) => this.numbering.levelIndent('bullet', i + 1).left === left);
    const indent = this.indent(found ?? 0);
    this.kind = 'bullet';
    return { prefix: `${indent}- [${ticked === '1' || ticked === 'true' ? 'x' : ' '}] `, dropMark: true };
  }

  /**
   * A plain paragraph that is indented like the text of an item above it sits under that item; a code block (a shaded paragraph) keeps its own
   * step in from there.
   */
  under(paragraph: Element | undefined): { indent: string; code: boolean } | null {
    if (this.depth < 0) return null;
    const ind = child(child(paragraph, 'w:pPr'), 'w:ind');
    if (!ind || attr(ind, 'w:hanging') || attr(ind, 'w:firstLine') || child(child(paragraph, 'w:pPr'), 'w:pStyle')) return null;
    const code = child(child(paragraph, 'w:pPr'), 'w:shd') !== undefined;
    const left = Number(attr(ind, 'w:left') ?? NaN) - (code ? CODE_BLOCK_BASE_INDENT : 0);
    for (let level = this.depth; level >= 0; level--) {
      if (this.numbering.levelIndent(this.kind, level + 1).left === left) return { indent: INDENT.repeat(level + 1), code };
    }
    return null;
  }

  private indent(level: number): string {
    this.depth = Math.min(level, this.depth + 1);
    return INDENT.repeat(this.depth);
  }

  /** The number that Word shows on this item. */
  private count(numId: string, level: number): number {
    const key = `${numId}:${level}`;
    const next = this.counts.has(key) ? (this.counts.get(key) as number) + 1 : this.start(numId, level);
    this.counts.set(key, next);
    for (let deeper = level + 1; deeper < LEVELS; deeper++) this.counts.delete(`${numId}:${deeper}`);
    this.kind = 'numbered';
    return next;
  }

  private start(numId: string, level: number): number {
    const num = (this.ast.numbering?.concreteNum as Record<string, Element> | undefined)?.[numId];
    const override = Array.from(num?.getElementsByTagName('w:lvlOverride') ?? []).find((o) => o.getAttribute('w:ilvl') === String(level));
    const definition = (this.ast.numbering?.abstractNum as Record<string, Element> | undefined)?.[attr(child(num, 'w:abstractNumId')) ?? ''];
    const lvl = Array.from(definition?.getElementsByTagName('w:lvl') ?? []).find((l) => l.getAttribute('w:ilvl') === String(level));
    const written = Number(attr(child(override, 'w:startOverride')) ?? attr(child(lvl, 'w:start')) ?? 1);
    return Number.isInteger(written) && written >= 0 ? written : 1;
  }
}
