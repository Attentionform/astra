/**
 * Which edits Word records with Track Changes, and what kind of revision mark each one gets.
 *
 * One table decides it for every action and sub-operation, and one function says whether tracking was asked for: an
 * explicit `trackChanges` on the operation (flat or in `params`) wins; otherwise the document setting (`w:trackRevisions`)
 * decides. No operation reads the setting by itself.
 *
 * - `content`: inserted or deleted content (`w:ins`, `w:del`).
 * - `property`: a changed property (`w:rPrChange`, `w:pPrChange`, `w:sectPrChange`, `w:tblPrChange`, `w:trPrChange`, `w:tcPrChange`).
 * - `move`: a moved paragraph (`w:moveFrom`, `w:moveTo`).
 * - `notTrackable`: Word has no revision mark for it (comments, bookmarks, style definitions, document properties).
 *   The operation is applied and the batch result says it was not tracked.
 * - `nonEdit`: not an edit of the content (accept, reject, resolve).
 */
export type TrackingClass = 'content' | 'property' | 'move' | 'notTrackable' | 'nonEdit';

export interface TrackingEntry {
  cls: TrackingClass;
  /** Why the edit is not tracked (`notTrackable` only). */
  reason?: string;
}

const content: TrackingEntry = { cls: 'content' };
const property: TrackingEntry = { cls: 'property' };
const nonEdit: TrackingEntry = { cls: 'nonEdit' };
const not = (reason: string): TrackingEntry => ({ cls: 'notTrackable', reason });

/** Keyed by `action` or `action.operation`. Table sub-operations are keyed `table.<op>`. */
export const TRACKING_TABLE: Readonly<Record<string, TrackingEntry>> = {
  insert: content,
  replace: content,
  delete: content,
  style: property,
  clearFormat: property,
  move: { cls: 'move' },
  'table.updateCell': content,
  'table.setCaption': content,
  'table.addRow': content,
  'table.deleteRow': content,
  'table.addColumn': content,
  'table.deleteColumn': content,
  'table.mergeCells': content,
  'table.splitCell': content,
  'table.setBorder': property,
  'table.setShading': property,
  'table.setColumnWidths': property,
  'table.setColumnWidth': property,
  'table.setHeaderRepeat': property,
  'table.setCantSplit': property,
  'table.setVerticalAlign': property,
  'table.setCellShading': property,
  'table.setRowHeight': property,
  'table.setRowHeights': property,
  'table.setTableWidth': property,
  'table.setCellAlignment': property,
  'table.setTableAlignment': property,
  'table.setCellPadding': property,
  'table.setCellTextColor': property,
  'table.setKeepTogether': property,
  'section.setColumns': property,
  'section.split': content,
  'section.merge': content,
  pageSetup: property,
  'namedStyle.apply': property,
  'namedStyle.create': not('a style definition has no revision mark in Word'),
  'namedStyle.modify': not('a style definition has no revision mark in Word'),
  'namedStyle.delete': not('a style definition has no revision mark in Word'),
  'field.insertTOC': content,
  'field.insertPageNumber': content,
  'field.insertWordCount': content,
  'field.updateFields': content,
  'equation.insert': content,
  'equation.replace': content,
  'list.create': property,
  'list.continue': property,
  'list.changeLevel': property,
  'list.remove': property,
  'headerFooter.set': content,
  'headerFooter.remove': content,
  'chart.insert': content,
  'chart.update': content,
  'chart.updateView3D': property,
  'image.insert': content,
  'image.resize': property,
  'image.reposition': property,
  'image.setWrap': property,
  'image.setCaption': content,
  'image.delete': content,
  'image.setAltText': property,
  callout: content,
  'footnote.insert': content,
  'endnote.insert': content,
  watermark: content,
  pageBorder: property,
  coverPage: content,
  'hyperlink.insert': content,
  'bookmark.insert': not('a bookmark has no revision mark in Word'),
  'comment.insert': not('a comment has no revision mark in Word; it carries its own author and date'),
  'comment.reply': not('a comment has no revision mark in Word; it carries its own author and date'),
  'comment.resolve': nonEdit,
  'comment.unresolve': nonEdit,
  'comment.delete': not('deleting a comment has no revision mark in Word'),
  'trackedChange.acceptAll': nonEdit,
  'trackedChange.rejectAll': nonEdit,
  'trackedChange.accept': nonEdit,
  'trackedChange.reject': nonEdit,
  'trackedChange.insert': content,
  'trackedChange.delete': content,
  metadata: not('document properties have no revision mark in Word'),
};

const rec = (value: unknown): Record<string, unknown> | undefined =>
  value && typeof value === 'object' && !Array.isArray(value) ? (value as Record<string, unknown>) : undefined;

/** The entry for an operation, or undefined when the action is not in the table (a new action must be added). */
export function trackingEntryOf(op: unknown): TrackingEntry | undefined {
  const o = rec(op);
  if (!o || typeof o.action !== 'string') return undefined;
  const params = rec(o.params);
  // The table operation names its sub-operation `operation`, `op` or in params.
  const sub = (typeof o.operation === 'string' ? o.operation : undefined)
    ?? (typeof o.op === 'string' ? o.op : undefined)
    ?? (typeof params?.operation === 'string' ? params.operation : undefined)
    ?? (typeof params?.op === 'string' ? params.op : undefined);
  if (sub !== undefined && TRACKING_TABLE[`${o.action}.${sub}`]) return TRACKING_TABLE[`${o.action}.${sub}`];
  if (TRACKING_TABLE[o.action]) return TRACKING_TABLE[o.action];
  if (sub === undefined) {
    // Actions whose sub-operation defaults when omitted (chart, image, equation, footnote, hyperlink, bookmark).
    const defaulted = Object.keys(TRACKING_TABLE).find(key => key.startsWith(`${o.action}.`));
    if (defaulted) return TRACKING_TABLE[defaulted];
  }
  return undefined;
}

/**
 * Whether tracking is on for an operation: an explicit `trackChanges` (flat or in `params`) wins, otherwise the
 * document setting.
 */
export function trackingRequested(op: unknown, documentSetting: boolean | undefined): boolean {
  const o = rec(op);
  const explicit = rec(o?.params)?.trackChanges ?? o?.trackChanges;
  return explicit !== undefined ? explicit === true : documentSetting === true;
}

/** One edit that was applied without a revision mark, with the reason. */
export interface NotTracked {
  operationIndex: number;
  action: string;
  reason: string;
}
