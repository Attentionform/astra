import { linesPerPageFromSectPr } from './sect-pr';

/**
 * IN-07: renderer-compatible embedded nodePages for getStructuralSummary.
 * Explicit page-break nodes consume exactly like the canvas paginator
 * (break maps to the new page); density fallback uses geometry-scaled
 * lines-per-page with the same ~12 words/line + table/image weights as
 * visual_review so the two estimates cannot diverge from each other.
 * Exported for unit tests.
 */
export function buildEmbeddedNodePages(
  nodes: { id: string; type?: string; preview?: string; text?: string; metadata?: Record<string, unknown>; rawXml?: string }[],
  sectPrXml?: string
): { nodePages: Record<string, number>; totalPages: number; linesPerPage: number } {
  const nodePages: Record<string, number> = {};
  let currentPage = 1;
  // The highest page that holds a node. A node that fills its page moves `currentPage` on for the next node;
  // when no node follows, that page does not exist, so the total follows this value, not `currentPage`.
  let highestPage = 1;
  let lineCount = 0;
  const LINES_PER_PAGE = linesPerPageFromSectPr(sectPrXml);
  const list = Array.isArray(nodes) ? nodes : [];
  for (const node of list) {
    const rec = node as unknown as Record<string, unknown>;
    const id = rec['id'];
    if (typeof id !== 'string' || id.length === 0) continue;
    const raw: string = typeof rec['rawXml'] === 'string' ? (rec['rawXml'] as string) : '';
    const nodeType = rec['type'];
    const preview = rec['preview'];
    const isBreak =
      nodeType === 'pageBreak' ||
      preview === '[Page Break]' ||
      (typeof raw === 'string' && raw.includes('w:type="page"'));
    if (isBreak) {
      currentPage++;
      lineCount = 0;
      nodePages[id] = currentPage;
      highestPage = Math.max(highestPage, currentPage);
      continue;
    }
    nodePages[id] = currentPage;
    highestPage = Math.max(highestPage, currentPage);
    const textVal = rec['text'];
    const previewVal = rec['preview'];
    const text: string = typeof textVal === 'string' ? textVal : typeof previewVal === 'string' ? previewVal : '';
    if (nodeType === 'table') {
      const meta = rec['metadata'] as { tableDimensions?: { rows?: unknown } } | undefined;
      const rowsVal = meta?.tableDimensions?.rows;
      const rows = typeof rowsVal === 'number' && Number.isFinite(rowsVal) ? rowsVal : 3;
      lineCount += rows + 2;
    } else if (nodeType === 'image' || nodeType === 'chart3d' || nodeType === 'chart') {
      lineCount += 15;
    } else {
      const words = String(text).split(/\s+/).filter(Boolean).length;
      lineCount += Math.max(1, Math.ceil(words / 12));
    }
    if (lineCount >= LINES_PER_PAGE) {
      currentPage++;
      lineCount = 0;
    }
    // A paragraph that carries a section break ends the page, unless the next section continues on it.
    if (nodeType !== 'table' && /<w:pPr>(?:(?!<\/w:pPr>)[^])*<w:sectPr[\s>]/.test(raw) && !/<w:type w:val="continuous"\s*\/>/.test(raw)) {
      if (lineCount > 0) { currentPage++; lineCount = 0; }
      else if (nodePages[id] === currentPage) { currentPage++; }
    }
  }
  return { nodePages, totalPages: highestPage, linesPerPage: LINES_PER_PAGE };
}

/**
 * The nodes in the order of the document. A node that is not in the body (a cell-scoped node, a node that was removed) goes last, in the
 * order that it came.
 */
export function inDocumentOrder<T extends { id: string }>(documentDom: Document | undefined, nodes: T[]): T[] {
  const body = documentDom?.getElementsByTagName?.('w:body')?.[0];
  if (!body) return nodes;
  const position = new Map<string, number>();
  let next = 0;
  const walk = (el: Element): void => {
    const id = el.getAttribute?.('data-astra-id');
    if (id && !position.has(id)) position.set(id, next++);
    for (let c = el.firstChild; c; c = c.nextSibling) {
      if (c.nodeType === 1) {
        // A paragraph or table is a node; do not descend into a table, whose cells hold scoped nodes.
        if ((c as Element).tagName === 'w:tbl' || (c as Element).tagName === 'w:p') {
          const cid = (c as Element).getAttribute('data-astra-id');
          if (cid && !position.has(cid)) position.set(cid, next++);
          continue;
        }
        walk(c as Element);
      }
    }
  };
  walk(body);
  const rank = (n: T): number => position.get(n.id) ?? Number.MAX_SAFE_INTEGER;
  return nodes.map((n, i) => ({ n, i })).sort((a, b) => rank(a.n) - rank(b.n) || a.i - b.i).map((x) => x.n);
}
