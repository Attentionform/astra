import { toError } from '../errors';

/** What `insert type:'table'` takes about the look of the new table, read and checked before the document changes. */
export interface InsertTableLook {
  /** The id of a table style of the document, when one other than the default grid is asked for. */
  styleId?: string;
  /** The column widths in twips, one for each column, when the caller gives them. */
  widths?: number[];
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
    if (!Array.isArray(widths) || widths.length !== columns || widths.some((w) => typeof w !== 'number' || !Number.isInteger(w) || w <= 0)) {
      throw toError(
        'E_VALIDATION',
        `insert table widths must be ${columns} positive whole numbers, one for each column (got ${JSON.stringify(widths).slice(0, 80)})`,
        'give widths in twips (1440 is one inch), for example widths:[3000, 6360], or omit them to fit the text width.'
      );
    }
    look.widths = widths as number[];
  }

  const style = pick('tableStyle');
  if (style !== undefined) {
    const styles = Array.from(parser?.getStylesDom()?.getElementsByTagName('w:style') ?? []).filter((el) => el.getAttribute('w:type') === 'table');
    const wanted = String(style).replace(/\s+/g, '').toLowerCase();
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
