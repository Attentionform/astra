/** The parts of a table style: lines around and inside the table, the look of the header row and the fill of every other row. */
import { createWordElement } from './ns';
import { sortChildrenBySchema, TCPR_CHILD_ORDER } from './schema-order';
import { requireBorderLine, requireBorderSize, requireColour } from '../operations/colour';

export interface TableLine {
  style?: string;
  /** Width in eighths of a point. */
  sz?: number;
  color?: string;
}

export interface TableStyleParts {
  tableBorders?: Partial<Record<'top' | 'bottom' | 'left' | 'right' | 'insideH' | 'insideV', TableLine>>;
  headerRow?: { bold?: boolean; color?: string; fill?: string; borderBottom?: TableLine };
  bandFill?: string;
}

export const TABLE_STYLE_KEYS = ['tableBorders', 'headerRow', 'bandFill'] as const;

const SIDES = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'] as const;
const STYLE_ORDER = ['w:name', 'w:aliases', 'w:basedOn', 'w:next', 'w:link', 'w:uiPriority', 'w:semiHidden', 'w:unhideWhenUsed', 'w:qFormat', 'w:locked', 'w:rsid', 'w:pPr', 'w:rPr', 'w:tblPr', 'w:trPr', 'w:tcPr', 'w:tblStylePr'];

const elementsOf = (el: Element): Element[] => Array.from(el.childNodes as unknown as ArrayLike<Element>).filter((n) => n.nodeType === 1);

function childOf(parent: Element, tag: string): Element {
  const found = elementsOf(parent).find((el) => el.tagName === tag);
  if (found) return found;
  const made = createWordElement(parent.ownerDocument!, tag);
  parent.appendChild(made);
  return made;
}

function setLine(holder: Element, side: string, line: TableLine): void {
  const el = childOf(holder, `w:${side}`);
  el.setAttribute('w:val', requireBorderLine(`${side} line style`, line.style));
  el.setAttribute('w:sz', String(requireBorderSize(`${side} line sz`, line.sz, 4)));
  el.setAttribute('w:space', '0');
  el.setAttribute('w:color', line.color ? requireColour(`${side} line color`, line.color, { allowAuto: true }) : 'auto');
}

function setFill(tcPr: Element, fill: string, what: string): void {
  const shd = childOf(tcPr, 'w:shd');
  shd.setAttribute('w:val', 'clear');
  shd.setAttribute('w:color', 'auto');
  shd.setAttribute('w:fill', requireColour(what, fill, { allowAuto: true }));
}

/** The formatting a table style gives the rows of one kind (`firstRow`, `band1Horz`). */
function partOf(style: Element, type: string): Element {
  const found = elementsOf(style).find((el) => el.tagName === 'w:tblStylePr' && el.getAttribute('w:type') === type);
  if (found) return found;
  const made = createWordElement(style.ownerDocument!, 'w:tblStylePr');
  made.setAttribute('w:type', type);
  style.appendChild(made);
  return made;
}

/** Writes the given parts into a table style, leaving the others as they are. */
export function applyTableStyleParts(style: Element, parts: TableStyleParts): void {
  if (parts.tableBorders) {
    const tblPr = childOf(style, 'w:tblPr');
    const borders = childOf(tblPr, 'w:tblBorders');
    for (const side of SIDES) {
      const line = parts.tableBorders[side];
      if (line) setLine(borders, side, line);
    }
    sortChildrenBySchema(borders, SIDES.map((side) => `w:${side}`));
  }
  const header = parts.headerRow;
  if (header) {
    const row = partOf(style, 'firstRow');
    if (header.bold !== undefined || header.color !== undefined) {
      const rPr = childOf(row, 'w:rPr');
      if (header.bold !== undefined) {
        const bold = childOf(rPr, 'w:b');
        if (header.bold) bold.removeAttribute('w:val');
        else bold.setAttribute('w:val', '0');
      }
      if (header.color !== undefined) childOf(rPr, 'w:color').setAttribute('w:val', requireColour('headerRow color', header.color, { allowAuto: true }));
      sortChildrenBySchema(rPr, ['w:b', 'w:color']);
    }
    if (header.borderBottom || header.fill !== undefined) {
      const tcPr = childOf(row, 'w:tcPr');
      if (header.borderBottom) setLine(childOf(tcPr, 'w:tcBorders'), 'bottom', header.borderBottom);
      if (header.fill !== undefined) setFill(tcPr, header.fill, 'headerRow fill');
      sortChildrenBySchema(tcPr, TCPR_CHILD_ORDER);
    }
    sortChildrenBySchema(row, ['w:pPr', 'w:rPr', 'w:tblPr', 'w:trPr', 'w:tcPr']);
  }
  if (parts.bandFill !== undefined) {
    // Word bands the rows only when the style says how many rows one band holds.
    childOf(childOf(style, 'w:tblPr'), 'w:tblStyleRowBandSize').setAttribute('w:val', '1');
    sortChildrenBySchema(childOf(style, 'w:tblPr'), ['w:tblStyleRowBandSize', 'w:tblStyleColBandSize', 'w:tblInd', 'w:tblBorders', 'w:tblCellMar']);
    setFill(childOf(partOf(style, 'band1Horz'), 'w:tcPr'), parts.bandFill, 'bandFill');
  }
  sortChildrenBySchema(style, STYLE_ORDER);
}

/** The preset of printed papers: a heavy line above and below, a light one under the header row, and no other lines. */
export function ensureBooktabs(styles: Document): string {
  const all = Array.from(styles.getElementsByTagName('w:style'));
  const found = all.find((el) => (el.getAttribute('w:styleId') ?? '').toLowerCase() === 'booktabs');
  if (found) return found.getAttribute('w:styleId') as string;
  const style = createWordElement(styles, 'w:style');
  style.setAttribute('w:type', 'table');
  style.setAttribute('w:customStyle', '1');
  style.setAttribute('w:styleId', 'Booktabs');
  childOf(style, 'w:name').setAttribute('w:val', 'Booktabs');
  if (all.some((el) => el.getAttribute('w:styleId') === 'TableNormal')) childOf(style, 'w:basedOn').setAttribute('w:val', 'TableNormal');
  childOf(style, 'w:qFormat');
  const heavy = { sz: 12, color: '000000' };
  applyTableStyleParts(style, { tableBorders: { top: heavy, bottom: heavy }, headerRow: { borderBottom: { sz: 6, color: '000000' } } });
  styles.documentElement.appendChild(style);
  return 'Booktabs';
}

/** A colour at least this light has a contrast under 3 to 1 against white paper. */
const LIGHT = 0.3;

/** The relative luminance of a `w:fill` or `w:color` value, or nothing for `auto` and a missing value. */
function luminanceOf(value: string | null): number | undefined {
  if (!value || !/^[0-9a-f]{6}$/i.test(value)) return undefined;
  const [r, g, b] = [0, 2, 4].map((at) => parseInt(value.slice(at, at + 2), 16) / 255).map((c) => (c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4));
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

/**
 * Puts a table style on a table. Lines and shading set on the table or its cells would hide what the style draws, so they go, and with a
 * cell's shading the text colour that was chosen for it.
 */
export function putTableStyle(tbl: Element, styleId: string): void {
  const doc = tbl.ownerDocument!;
  const tblPr = elementsOf(tbl).find((el) => el.tagName === 'w:tblPr') ?? (tbl.insertBefore(createWordElement(doc, 'w:tblPr'), tbl.firstChild) as Element);
  for (const el of elementsOf(tblPr)) if (['w:tblStyle', 'w:tblBorders', 'w:shd', 'w:tblLook'].includes(el.tagName)) tblPr.removeChild(el);
  const name = createWordElement(doc, 'w:tblStyle');
  name.setAttribute('w:val', styleId);
  tblPr.insertBefore(name, tblPr.firstChild);
  const look = createWordElement(doc, 'w:tblLook');
  for (const [flag, on] of Object.entries({ firstRow: true, lastRow: false, firstColumn: false, lastColumn: false, noHBand: false, noVBand: true })) look.setAttribute(`w:${flag}`, on ? '1' : '0');
  tblPr.appendChild(look);
  for (const row of elementsOf(tbl).filter((el) => el.tagName === 'w:tr')) {
    for (const cell of elementsOf(row).filter((el) => el.tagName === 'w:tc')) {
      const tcPr = elementsOf(cell).find((el) => el.tagName === 'w:tcPr');
      if (!tcPr) continue;
      let dark = false;
      for (const el of elementsOf(tcPr)) {
        if (el.tagName === 'w:tcBorders') tcPr.removeChild(el);
        else if (el.tagName === 'w:shd') {
          const fill = luminanceOf(el.getAttribute('w:fill'));
          dark ||= fill !== undefined && fill < LIGHT;
          tcPr.removeChild(el);
        }
      }
      if (!dark) continue;
      // Light text was chosen for the dark shading and cannot be read without it. Any other colour is the author's and stays.
      for (const colour of Array.from(cell.getElementsByTagName('w:color'))) {
        if ((luminanceOf(colour.getAttribute('w:val')) ?? 0) >= LIGHT) colour.parentNode?.removeChild(colour);
      }
    }
  }
}
