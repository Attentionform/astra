import { textWidthTwipsOf } from './chart-size';
import { percentOf, sidesOf, widthOnPage } from '../page/size';
import { parseLength } from '../page/length';
import { toError } from '../errors';
import { ensureBooktabs } from '../ooxml/table-style';

/** What `insert type:'table'` takes about the look of the new table, read and checked before the document changes. */
export interface InsertTableLook {
  /** The id of a table style of the document, when one other than the default grid is asked for. */
  styleId?: string;
  /** The column widths, one for each column, when the caller gives them: twips, or shares of the table's width such as "30%". */
  widths?: number[] | string[];
  /** The width of the table: "text", "page", a share, a length or twips. */
  width?: number | string;
  /** How far the table stands from the left margin: a length or twips; a minus value goes into the margin. */
  indent?: number | string;
  /** The alignment of the text of each column, when the caller gives it. */
  columnAlign?: string[];
  /** True when the table is to have no lines. */
  borderless?: boolean;
}

interface StyleSheet {
  getStylesDom(): Document | null;
}

export function readInsertTableLook(op: object, columns: number, parser?: StyleSheet): InsertTableLook {
  const flat = op as Record<string, unknown>;
  const nested = (flat.params ?? {}) as Record<string, unknown>;
  const pick = (key: string): unknown => flat[key] ?? nested[key];
  const look: InsertTableLook = {};

  const widths = pick('widths') ?? pick('columnWidths');
  if (widths !== undefined) {
    const counted = Array.isArray(widths) && widths.every((w) => typeof w === 'number' && Number.isInteger(w) && w > 0);
    const shared = Array.isArray(widths) && widths.every((w) => typeof w === 'string' && percentOf(w, 'insert table widths') !== undefined);
    const whole = shared && Math.abs((widths as string[]).reduce((sum, w) => sum + (percentOf(w, 'insert table widths') as number), 0) - 100) < 0.5;
    if (!Array.isArray(widths) || widths.length !== columns || !(counted || whole)) {
      throw toError(
        'E_VALIDATION',
        `insert table widths must be ${columns} positive whole numbers, or ${columns} shares that add up to 100%, one for each column (got ${JSON.stringify(widths).slice(0, 80)})`,
        'give widths in twips (1440 is one inch), for example widths:[3000, 6360], shares such as widths:["30%","70%"], or omit them to fit the text width.'
      );
    }
    look.widths = widths as number[] | string[];
  }

  const width = pick('width');
  if (width !== undefined) {
    if (typeof width !== 'number' && typeof width !== 'string') {
      throw toError('E_VALIDATION', `insert table width must be "text", "page", a share such as "50%", a length or twips (got ${JSON.stringify(width).slice(0, 40)})`, 'pass width:"page", for example.');
    }
    if (typeof look.widths?.[0] === 'number') {
      throw toError('E_VALIDATION', 'insert table has both width and column widths in twips, which already say how wide the table is', 'leave out width, or give widths as shares such as ["30%","70%"].');
    }
    look.width = width;
  }

  const indent = pick('indent');
  if (indent !== undefined) {
    if (typeof indent !== 'number' && typeof indent !== 'string') {
      throw toError('E_VALIDATION', `insert table indent must be a length such as "10mm" or twips (got ${JSON.stringify(indent).slice(0, 40)})`, 'pass indent:720, for example.');
    }
    if (look.width === 'page') {
      throw toError('E_VALIDATION', "a table as wide as the page starts at the paper's edge, so it takes no indent", 'leave out indent, or give a width that is not "page".');
    }
    look.indent = indent;
  }

  const align = pick('columnAlign');
  if (align !== undefined) {
    if (!Array.isArray(align) || align.length !== columns || align.some((a) => a !== 'left' && a !== 'center' && a !== 'right')) {
      throw toError(
        'E_VALIDATION',
        `insert table columnAlign must be ${columns} of 'left', 'center' or 'right', one for each column (got ${JSON.stringify(align).slice(0, 80)})`,
        `give one for every column, for example columnAlign:${JSON.stringify(Array.from({ length: Math.min(columns, 6) }, (_, i) => (i === 0 ? 'left' : 'right')))}.`
      );
    }
    look.columnAlign = align as string[];
  }

  const borders = pick('borders');
  if (borders !== undefined) {
    if (borders !== 'all' && borders !== 'none') {
      throw toError('E_VALIDATION', `insert table borders is '${String(borders).slice(0, 30)}'`, "pass borders:'none' for a table without lines, or omit it.");
    }
    look.borderless = borders === 'none';
  }

  const style = pick('tableStyle');
  if (style !== undefined) {
    const wanted = String(style).replace(/\s+/g, '').toLowerCase();
    // The preset is added to a document that does not have it yet.
    const sheet = parser?.getStylesDom();
    if (wanted === 'booktabs' && sheet) ensureBooktabs(sheet);
    const styles = Array.from(sheet?.getElementsByTagName('w:style') ?? []).filter((el) => el.getAttribute('w:type') === 'table');
    const found = styles.find((el) => (el.getAttribute('w:styleId') ?? '').toLowerCase() === wanted);
    const names = styles.map((el) => el.getAttribute('w:styleId') ?? '').filter(Boolean);
    if (found) {
      const id = found.getAttribute('w:styleId') as string;
      if (id !== 'TableGrid') look.styleId = id;
    } else if (wanted !== 'tablegrid') {
      throw toError(
        'E_VALIDATION',
        `the document has no table style '${String(style).slice(0, 60)}'`,
        `name one of its table styles (${['TableGrid', ...names.filter((n) => n !== 'TableGrid')].join(', ')}), or omit tableStyle for the grid.`
      );
    }
  }
  return look;
}

/** The column widths and the indent in twips on the page that the table goes into; each is undefined when the caller asked for nothing. */
export function tableSizeOn(look: InsertTableLook, columns: number, pageSetup: Parameters<typeof widthOnPage>[1]): { widths?: number[]; total?: number; indent?: number } {
  const indent = look.width === 'page' ? -sidesOf(pageSetup).left : look.indent === undefined ? undefined : parseLength(look.indent, 'insert table indent');
  if (typeof look.widths?.[0] === 'number') return { widths: look.widths as number[], indent };
  const total = look.width === undefined ? undefined : widthOnPage(look.width, pageSetup, 'insert table width');
  if (total !== undefined && (total < columns * 100 || total > 31680)) {
    throw toError('E_VALIDATION', `insert table width of ${total} twips cannot hold ${columns} column(s)`, 'give a width from 100 twips a column to 31680 twips (22 inches).');
  }
  if (look.widths === undefined) return { total, indent };
  const whole = total ?? textWidthTwipsOf(pageSetup);
  return { widths: sharesToTwips(look.widths as string[], whole, 'insert table widths'), total: whole, indent };
}

/** Shares such as "30%" as twips of `whole`; the last column takes what the rounding leaves. */
export function sharesToTwips(shares: unknown[], whole: number, what: string): number[] {
  const widths = shares.map((share, index) => {
    const percent = typeof share === 'string' ? percentOf(share, what) : undefined;
    if (percent === undefined) throw toError('E_VALIDATION', `${what}[${index}] is not a share (got ${JSON.stringify(share)})`, 'give every column as a share such as "30%", or every column in twips.');
    return Math.round((whole * percent) / 100);
  });
  widths[widths.length - 1] += whole - widths.reduce((a, b) => a + b, 0);
  return widths;
}
