/**
 * The page number that a section prints for a physical page. A table of contents shows the numbers that the footers show, so when a section
 * restarts the numbering (a cover that is not numbered, then Contents as page 1) the estimated physical page has to be converted before it is
 * written. Used for estimates only: a layout from a renderer is corrected by `visual/toc-pages.ts`, which knows the pages exactly.
 */
import { printedPageLabel, type SectionInfo } from '../visual/toc-pages';

const kids = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);

function sectionInfoOf(sectPr: Element | undefined): SectionInfo {
  const info: SectionInfo = { type: 'nextPage', marker: null };
  if (!sectPr) return info;
  for (const child of kids(sectPr)) {
    if (child.tagName === 'w:type') info.type = child.getAttribute('w:val') ?? 'nextPage';
    if (child.tagName === 'w:pgNumType') {
      const start = child.getAttribute('w:start');
      if (start !== null && /^-?\d+$/.test(start)) info.start = Number(start);
      const fmt = child.getAttribute('w:fmt');
      if (fmt) info.format = fmt;
    }
  }
  return info;
}

/** A paragraph that holds a page break and no words. */
const isLonePageBreak = (paragraph: Element): boolean =>
  Array.from(paragraph.getElementsByTagName('w:br')).some((br) => br.getAttribute('w:type') === 'page') &&
  Array.from(paragraph.getElementsByTagName('w:t')).every((t) => (t.textContent ?? '').trim() === '');

/**
 * Builds the conversion from a node and its estimated physical page to the page that its section prints. A document with one section, or with
 * sections that do not change the numbering, converts to the same number. When the numbering cannot be worked out (a page start that is not
 * known, a format that is not a plain number) the physical page is kept.
 */
export function printedPageEstimator(
  body: Element | null | undefined,
  nodePages: Record<string, number> | undefined,
): (nodeId: string, physicalPage: number) => number {
  const keep = (_id: string, page: number): number => page;
  if (!body || !nodePages) return keep;
  const sections: SectionInfo[] = [];
  const firstNode: Array<string | undefined> = [];
  // A section that opens with a page break starts on the page before the one the break's paragraph is counted on.
  const breaks = new Set<string>();
  const sectionOf = new Map<string, number>();
  let open: string[] = [];
  const close = (sectPr: Element | undefined): void => {
    const index = sections.length;
    sections.push({ ...sectionInfoOf(sectPr), marker: String(index) });
    firstNode.push(open[0]);
    for (const id of open) sectionOf.set(id, index);
    open = [];
  };
  // Blocks in document order, through content controls (a table of contents is one), never into a table or a paragraph.
  const visit = (parent: Element): void => {
    for (const child of kids(parent)) {
      if (child.tagName === 'w:sectPr') continue;
      if (child.tagName === 'w:p' || child.tagName === 'w:tbl') {
        const id = child.getAttribute('data-astra-id');
        if (id) open.push(id);
        if (id && child.tagName === 'w:p' && isLonePageBreak(child)) breaks.add(id);
        if (child.tagName === 'w:p') {
          const pPr = kids(child).find((k) => k.tagName === 'w:pPr');
          const sectPr = pPr ? kids(pPr).find((k) => k.tagName === 'w:sectPr') : undefined;
          if (sectPr) close(sectPr);
        }
      } else visit(child);
    }
  };
  visit(body);
  close(kids(body).find((k) => k.tagName === 'w:sectPr'));
  if (sections.length < 2 || sections.every((s) => s.start === undefined && s.format === undefined)) return keep;
  const starts = new Map<string, number>();
  for (let i = 0; i < sections.length; i++) {
    const first = firstNode[i];
    const page = first === undefined ? undefined : nodePages[first];
    if (page !== undefined) starts.set(String(i), i > 0 && breaks.has(first!) ? page - 1 : page);
  }
  return (nodeId, physicalPage) => {
    const index = sectionOf.get(nodeId);
    if (index === undefined) return physicalPage;
    const label = printedPageLabel(sections.map((s) => (starts.has(s.marker ?? '') ? s : { ...s, marker: null })), starts, physicalPage);
    return 'label' in label && /^\d+$/.test(label.label) ? Number(label.label) : physicalPage;
  };
}
