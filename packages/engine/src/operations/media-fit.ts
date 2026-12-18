/**
 * Pictures and charts follow a layout change.
 *
 * A picture or chart that was sized for a wide text area is cut off when columns or wider margins make the area narrower. After
 * such a change, every inline picture and chart of the section that is wider than its column (or its table cell), or taller than the
 * page, is made smaller with the same proportions. Nothing is made larger. Each one that changed is reported.
 */
import type { DocumentAST } from '../ast';
import { EMU_PER_INCH, contentBoxOf, textWidthTwipsOf } from './chart-size';
import { fitEquationTable, isEquationTable } from './equation-table';

const TWIPS_TO_EMU = EMU_PER_INCH / 1440;
/** The default left and right cell margin of Word, 0.075 in each side, in twips. */
const DEFAULT_CELL_MARGIN_TWIPS = 216;

const inches = (emu: number): string => String(Math.round((emu / EMU_PER_INCH) * 100) / 100);

function cellLimitEmu(drawing: Element): number | undefined {
  for (let n: Node | null = drawing.parentNode; n; n = n.parentNode) {
    if (n.nodeType !== 1 || (n as Element).tagName !== 'w:tc') continue;
    const tcW = Array.from((n as Element).childNodes).flatMap((c) => (c.nodeType === 1 && (c as Element).tagName === 'w:tcPr' ? Array.from(c.childNodes) : [])).find((c) => c.nodeType === 1 && (c as Element).tagName === 'w:tcW') as Element | undefined;
    const w = Number(tcW?.getAttribute('w:w'));
    if (tcW && tcW.getAttribute('w:type') === 'dxa' && Number.isFinite(w) && w > DEFAULT_CELL_MARGIN_TWIPS) return Math.floor((w - DEFAULT_CELL_MARGIN_TWIPS) * TWIPS_TO_EMU);
    return undefined;
  }
  return undefined;
}

// The blocks whose layout an operation of the running batch changed. A batch may change columns in steps, so they are judged at its end.
const asked = new WeakMap<DocumentAST, Set<Element>>();

/** Notes that the pictures and charts of a section must fit the layout the batch leaves them in. */
export function askMediaFit(ast: DocumentAST, sectionIndex: number): void {
  const blocks = asked.get(ast) ?? new Set<Element>();
  for (const node of ast.sections[sectionIndex]?.nodes ?? []) if (node.xml) blocks.add(node.xml as Element);
  asked.set(ast, blocks);
}

/** Forgets what was asked, at the start of a batch. */
export function forgetMediaFit(ast: DocumentAST): void {
  asked.delete(ast);
}

/** Fits everything that was asked for, each in the section it is in now. Returns one note for each one that was made smaller. */
export function fitAskedMedia(ast: DocumentAST): string[] {
  const blocks = asked.get(ast);
  if (!blocks) return [];
  asked.delete(ast);
  return ast.sections.flatMap((_, i) => fitMediaToSection(ast, i, blocks));
}

/**
 * Makes the pictures and charts of one section fit its column and page. Returns one note for each one that was made smaller.
 */
function fitMediaToSection(ast: DocumentAST, sectionIndex: number, blocks: ReadonlySet<Element>): string[] {
  const section = ast.sections[sectionIndex];
  if (!section) return [];
  const box = contentBoxOf(section.pageSetup);
  const notes: string[] = [];
  for (const node of section.nodes) {
    const el = node.xml as Element | undefined;
    if (!el || !blocks.has(el) || typeof el.getElementsByTagName !== 'function') continue;
    if (el.tagName === 'w:tbl' && isEquationTable(el)) {
      if (fitEquationTable(el, textWidthTwipsOf(section.pageSetup))) node.version += 1;
      continue;
    }
    let touched = false;
    for (const inline of Array.from(el.getElementsByTagName('wp:inline'))) {
      const extent = inline.getElementsByTagName('wp:extent')[0];
      const cx = Number(extent?.getAttribute('cx'));
      const cy = Number(extent?.getAttribute('cy'));
      if (!extent || !(cx > 0) || !(cy > 0)) continue;
      const cell = cellLimitEmu(inline);
      const room = cell !== undefined ? Math.min(box.widthEmu, cell) : box.widthEmu;
      const scale = Math.min(1, room / cx, box.heightEmu / cy);
      if (!(scale < 0.999) || room <= 0) continue;
      const width = Math.max(1, Math.floor(cx * scale));
      const height = Math.max(1, Math.round(cy * scale));
      extent.setAttribute('cx', String(width));
      extent.setAttribute('cy', String(height));
      for (const ext of Array.from(inline.getElementsByTagName('a:ext'))) {
        if (ext.parentNode && (ext.parentNode as Element).tagName === 'a:xfrm') {
          ext.setAttribute('cx', String(width));
          ext.setAttribute('cy', String(height));
        }
      }
      const isChart = inline.getElementsByTagName('c:chart').length > 0;
      const name = inline.getElementsByTagName('wp:docPr')[0]?.getAttribute('name');
      const where = cell !== undefined && cell < box.widthEmu ? 'the table cell' : box.widthEmu < cx && scale === box.widthEmu / cx ? 'the column' : 'the page';
      notes.push(
        `Resized ${isChart ? 'a chart' : 'a picture'}${name ? ` (${name})` : ''} in ${node.id} from ${inches(cx)} x ${inches(cy)} in to ${inches(width)} x ${inches(height)} in to fit ${where}, keeping its proportions. Pass fitMedia:false to leave pictures and charts as they are.`
      );
      touched = true;
    }
    if (touched) node.version += 1;
  }
  return notes;
}
