import { NUM_HEADINGS } from '../templates/design';
import { PPR_CHILD_ORDER, sortChildrenBySchema } from '../ooxml/schema-order';
import { createWordElement } from '../ooxml/ns';

/**
 * What composing Markdown onto a built-in template keeps of the template's design, beyond the title and the replaced body.
 *
 * - `bodyStyle`: composed body paragraphs take this paragraph style instead of Normal. The manuscript's body style carries the first-line
 *   indent and the double spacing.
 * - `keepLeadingHeading`: the template's first Heading 1 (the first chapter heading) stays when the Markdown does not begin with a
 *   chapter heading of its own, so the body starts on the chapter page.
 * - `headingNumbering`: composed Heading 1 and Heading 2 join this multilevel list at levels 0 and 1, as the template's own sections do.
 */
export interface TemplateProfile {
  bodyStyle?: string;
  keepLeadingHeading?: boolean;
  headingNumbering?: number;
}

const PROFILES: Readonly<Record<string, TemplateProfile>> = {
  novel: { bodyStyle: 'BodyText', keepLeadingHeading: true },
  'research-paper': { headingNumbering: NUM_HEADINGS },
  'research-paper-two-column': { headingNumbering: NUM_HEADINGS },
};

export function profileOf(template: string): TemplateProfile {
  return PROFILES[template] ?? {};
}

/** Whether the Markdown opens with a heading of level 1 or 2, which becomes a Heading 1 and so starts a chapter. */
export function opensWithChapterHeading(markdown: string): boolean {
  const first = markdown.split(/\r?\n/).find((line) => line.trim() !== '');
  return first !== undefined && /^ {0,3}#{1,2}[ \t]/.test(first);
}

/** The paragraph style of a node, or null. */
export function paragraphStyleOf(paragraph: Element): string | null {
  const props = Array.from(paragraph.childNodes).find((n) => n.nodeType === 1 && (n as Element).tagName === 'w:pPr') as Element | undefined;
  const style = props && Array.from(props.childNodes).find((n) => n.nodeType === 1 && (n as Element).tagName === 'w:pStyle') as Element | undefined;
  return style?.getAttribute('w:val') ?? null;
}

/** Puts a heading paragraph into the multilevel heading list at `level` (0 for Heading 1, 1 for Heading 2). */
export function joinHeadingList(paragraph: Element, numId: number, level: number): void {
  const doc = paragraph.ownerDocument;
  let props = Array.from(paragraph.childNodes).find((n) => n.nodeType === 1 && (n as Element).tagName === 'w:pPr') as Element | undefined;
  if (!props) {
    props = createWordElement(doc, 'w:pPr');
    paragraph.insertBefore(props, paragraph.firstChild);
  }
  for (const old of Array.from(props.childNodes)) if (old.nodeType === 1 && (old as Element).tagName === 'w:numPr') props.removeChild(old);
  const numPr = createWordElement(doc, 'w:numPr');
  const ilvl = createWordElement(doc, 'w:ilvl');
  ilvl.setAttribute('w:val', String(level));
  const id = createWordElement(doc, 'w:numId');
  id.setAttribute('w:val', String(numId));
  numPr.appendChild(ilvl);
  numPr.appendChild(id);
  props.appendChild(numPr);
  sortChildrenBySchema(props, PPR_CHILD_ORDER);
}
