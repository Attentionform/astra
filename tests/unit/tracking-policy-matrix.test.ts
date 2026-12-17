/**
 * Row 72: with Track Changes on, every edit that Word records is recorded. One table (src/tracking-policy.ts) says
 * what each action and sub-operation gets; this test checks it against the behaviour, edit by edit:
 *   - the output has revision marks,
 *   - Reject All gives the same content as the original,
 *   - Accept All gives the same content as the untracked edit.
 * Edits Word has no mark for are applied and reported in `notTracked`. An edit that is not in the table, or that the
 * table says is tracked but has no case here, fails. The list of unfinished operations is empty now (M5 emptied it); the route for one that is reported as not tracked stays.
 */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, createBlankDocxBuffer } from '@attentionform/astra-engine';
import { OperationSchema } from '../../packages/engine/src/operation-schema';
import { NOT_RECORDED_YET, TRACKING_TABLE, trackingEntryOf } from '../../packages/engine/src/tracking-policy';
import { contentDifferences } from '../helpers/same-content';
import { TABLE_SUBOP_KEYS } from '../../packages/engine/src/operation-params';

const SQUARE_PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGMQyXGGIwYIBUeyzhEQDgA4kQZx4mWoYQAAAABJRU5ErkJggg==';
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const P = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${P(text)}</w:tc>`;
const BODY =
  P('Alpha first paragraph with some words') +
  P('Beta second paragraph to edit') +
  P('Gamma third paragraph to move') +
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>` +
  `<w:tr>${cell('r1c1')}${cell('r1c2')}</w:tr><w:tr>${cell('r2c1')}${cell('r2c2')}</w:tr></w:tbl>` +
  // A heading, so that the table of contents has an entry to list.
  P('Delta last paragraph').replace('<w:p>', '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>');

function build(tracking: boolean): Buffer {
  const zip = new AdmZip(createBlankDocxBuffer('blank'));
  zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace(/<w:body>[\s\S]*?(<w:sectPr)/, `<w:body>${BODY}$1`)));
  let settings = zip.readAsText('word/settings.xml').replace(/<w:trackRevisions[^>]*\/>/, '');
  if (tracking) settings = settings.replace(/(<w:zoom[^>]*\/>)/, '$1<w:trackRevisions/>');
  zip.updateFile('word/settings.xml', Buffer.from(settings));
  return zip.toBuffer();
}

function withTracking(buffer: Buffer): Buffer {
  const zip = new AdmZip(buffer);
  zip.updateFile('word/settings.xml', Buffer.from(zip.readAsText('word/settings.xml').replace(/(<w:zoom[^>]*\/>)/, '$1<w:trackRevisions/>')));
  return zip.toBuffer();
}

interface Ids { p: string[]; tbl: string }
type Ops = (ids: Ids) => unknown[];

async function ids(): Promise<Ids> {
  const parser = new DocxParser(build(false));
  const ast = await parser.getAST();
  const nodes = ast.sections.flatMap((s) => s.nodes) as { id: string; type: string }[];
  return { p: nodes.filter((n) => n.type === 'paragraph').map((n) => n.id), tbl: nodes.find((n) => n.type === 'table')!.id };
}

async function pictureId(buffer: Buffer): Promise<string> {
  const ast = await new DocxParser(buffer).getAST();
  const found = ast.sections.flatMap((s) => s.nodes).find((n) => (n.metadata as { hasImage?: boolean }).hasImage);
  return found!.id;
}

async function apply(buffer: Buffer, operations: unknown[]) {
  const parser = new DocxParser(buffer);
  const ast = await parser.getAST();
  const result = await new OperationEngine(ast, parser).executeBatch({ operations } as never);
  return { result, bytes: parser.rezip(), parser };
}

async function resolve(buffer: Buffer, operation: 'acceptAll' | 'rejectAll') {
  const parser = new DocxParser(buffer);
  const ast = await parser.getAST();
  const result = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'trackedChange', operation }] } as never);
  expect(result.success, JSON.stringify(result.errors)).toBe(true);
  expect(result.revisionResolution?.unresolved ?? [], 'nothing may stay unresolved').toEqual([]);
  return parser.rezip();
}

const marks = (buffer: Buffer): number => {
  const zip = new AdmZip(buffer);
  return zip.getEntries()
    .filter((e) => /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(e.entryName))
    .map((e) => (zip.readAsText(e.entryName).match(/<w:(?:ins|del|moveFrom|moveTo|rPrChange|pPrChange|sectPrChange|tblPrChange|trPrChange|tcPrChange|tblGridChange|cellIns|cellDel|cellMerge)[ >]/g) ?? []).length)
    .reduce((a, b) => a + b, 0);
};

/** Operations that put something into the document first, untracked, for the edits of that thing. */
const SETUP: Record<string, Ops> = {
  fill: (i) => [{ action: 'replace', target: i.p[1], text: '[Client] signs' }, { action: 'namedStyle', operation: 'apply', styleName: 'Placeholder', target: i.p[1], match: '[Client]' }],
  // A section break in a paragraph of its own, as Word writes it: split with tracking on, then accept.
  'section.merge': (i) => [{ action: 'section', operation: 'split', target: i.p[1], trackChanges: true }, { action: 'trackedChange', operation: 'acceptAll' }],
  'headerFooter.set': () => [{ action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Old header' }],
  'headerFooter.remove': () => [{ action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Old header' }],
  'image.delete': (i) => [{ action: 'image', operation: 'insert', anchor: i.p[1], position: 'after', fileData: PNG, id: 'pic1' }],
  'image.setCaption': (i) => [{ action: 'image', operation: 'insert', anchor: i.p[1], position: 'after', fileData: PNG, id: 'pic1' }],
  'image.replace': (i) => [{ action: 'image', operation: 'insert', anchor: i.p[1], position: 'after', fileData: PNG, id: 'pic1' }],
};

/** Cases keyed like TRACKING_TABLE; each key has one or more variants (a different form of the same edit). */
const CASES: Record<string, Record<string, Ops>> = {
  insert: {
    paragraph: (i) => [{ action: 'insert', type: 'paragraph', anchor: i.p[1], position: 'after', text: 'Inserted paragraph' }],
    'paragraph with several lines': (i) => [{ action: 'insert', type: 'paragraph', anchor: i.p[1], position: 'before', text: 'Line one\nLine two' }],
    'empty paragraph': (i) => [{ action: 'insert', type: 'paragraph', anchor: i.p[0], position: 'after', text: '' }],
    pageBreak: (i) => [{ action: 'insert', type: 'pageBreak', anchor: i.p[1], position: 'after' }],
    divider: (i) => [{ action: 'insert', type: 'divider', anchor: i.p[1], position: 'after' }],
    horizontalRule: (i) => [{ action: 'insert', type: 'horizontalRule', anchor: i.p[1], position: 'after' }],
    table: (i) => [{ action: 'insert', type: 'table', anchor: i.p[1], position: 'after', headers: ['H1', 'H2'], rows: [['a', 'b'], ['c', 'd']] }],
    xml: (i) => [{ action: 'insert', type: 'xml', anchor: i.p[1], position: 'after', xml: '<w:p><w:r><w:t>From raw xml</w:t></w:r></w:p>' }],
    'xml with a hyperlink and two paragraphs': (i) => [{ action: 'insert', type: 'xml', anchor: i.p[0], position: 'before', xml: '<w:p><w:r><w:t>One </w:t></w:r><w:r><w:t>two</w:t></w:r></w:p><w:p><w:r><w:t>Three</w:t></w:r></w:p>' }],
  },
  replace: { replace: (i) => [{ action: 'replace', target: i.p[1], text: 'Beta second paragraph changed' }] },
  fill: { placeholder: () => [{ action: 'fill', values: { client: 'Acme' } }] },
  delete: {
    paragraph: (i) => [{ action: 'delete', target: i.p[2] }],
    'two paragraphs': (i) => [{ action: 'delete', target: [i.p[0], i.p[1]] }],
    table: (i) => [{ action: 'delete', target: i.tbl }],
  },
  style: {
    bold: (i) => [{ action: 'style', target: i.p[0], bold: true }],
    'bold on one word': (i) => [{ action: 'style', target: i.p[0], bold: true, match: 'first' }],
    'colour and size': (i) => [{ action: 'style', target: i.p[1], color: 'FF0000', fontSize: 14 }],
    alignment: (i) => [{ action: 'style', target: i.p[1], alignment: 'center' }],
    'indent and spacing': (i) => [{ action: 'style', target: [i.p[0], i.p[1]], indentLeft: 720, spacingAfter: 240 }],
    'text in a table cell': (i) => [{ action: 'style', target: `${i.tbl}:r1c1`, italic: true }],
  },
  clearFormat: { clearFormat: (i) => [{ action: 'style', target: i.p[0], bold: true }, { action: 'clearFormat', target: i.p[0] }] },
  move: { move: (i) => [{ action: 'move', target: i.p[2], anchor: i.p[0], position: 'before' }] },
  'namedStyle.apply': {
    heading: (i) => [{ action: 'namedStyle', operation: 'apply', styleName: 'Heading 1', target: i.p[1] }],
    'two paragraphs': (i) => [{ action: 'namedStyle', operation: 'apply', styleName: 'Heading 2', target: [i.p[0], i.p[2]] }],
  },
  'list.create': {
    bullet: (i) => [{ action: 'list', operation: 'create', target: [i.p[0], i.p[1]], listType: 'bullet' }],
    numbered: (i) => [{ action: 'list', operation: 'create', target: [i.p[0], i.p[1]], listType: 'numbered' }],
  },
  'list.continue': { continue: (i) => [{ action: 'list', operation: 'create', target: [i.p[0]], listType: 'numbered' }, { action: 'list', operation: 'continue', target: i.p[2], previousNodeId: i.p[0] }] },
  'list.changeLevel': { deeper: (i) => [{ action: 'list', operation: 'create', target: [i.p[0], i.p[1]], listType: 'bullet' }, { action: 'list', operation: 'changeLevel', target: i.p[1], delta: 1 }] },
  'list.remove': { remove: (i) => [{ action: 'list', operation: 'create', target: [i.p[0], i.p[1]], listType: 'bullet' }, { action: 'list', operation: 'remove', target: i.p[1] }] },
  pageSetup: {
    orientation: () => [{ action: 'pageSetup', orientation: 'landscape' }],
    margins: () => [{ action: 'pageSetup', margins: { top: 720, bottom: 720, left: 720, right: 720 } }],
  },
  'section.setColumns': { columns: () => [{ action: 'section', operation: 'setColumns', columns: 2 }] },
  pageBorder: { box: () => [{ action: 'pageBorder', style: 'single', sz: 8, color: '000000' }] },
  'table.setBorder': { all: (i) => [{ action: 'table', target: i.tbl, operation: 'setBorder', params: { border: 'all', color: '000000', sz: 8 } }] },
  'table.setShading': { header: (i) => [{ action: 'table', target: i.tbl, operation: 'setShading', params: { headerFill: 'DDDDDD' } }] },
  'table.setColumnWidths': { widths: (i) => [{ action: 'table', target: i.tbl, operation: 'setColumnWidths', params: { widths: [2000, 4000] } }] },
  'table.setColumnWidth': { one: (i) => [{ action: 'table', target: i.tbl, operation: 'setColumnWidth', params: { col: 1, width: 2500 } }] },
  'table.setHeaderRepeat': { header: (i) => [{ action: 'table', target: i.tbl, operation: 'setHeaderRepeat', params: { row: 1 } }] },
  'table.setCantSplit': { all: (i) => [{ action: 'table', target: i.tbl, operation: 'setCantSplit' }] },
  'table.setVerticalAlign': { center: (i) => [{ action: 'table', target: i.tbl, operation: 'setVerticalAlign', params: { vAlign: 'center', row: 1, col: 1 } }] },
  'table.setCellShading': { cell: (i) => [{ action: 'table', target: i.tbl, operation: 'setCellShading', params: { row: 1, col: 1, fill: 'FFFF00' } }] },
  'table.setRowHeight': { row: (i) => [{ action: 'table', target: i.tbl, operation: 'setRowHeight', params: { row: 1, height: 600 } }] },
  'table.setRowHeights': { all: (i) => [{ action: 'table', target: i.tbl, operation: 'setRowHeights', params: { heightTwips: 500 } }] },
  'table.setTableWidth': { width: (i) => [{ action: 'table', target: i.tbl, operation: 'setTableWidth', params: { widthTwips: 5000 } }] },
  'table.setCellAlignment': { cell: (i) => [{ action: 'table', target: i.tbl, operation: 'setCellAlignment', params: { row: 1, col: 1, align: 'center' } }] },
  'table.setTableAlignment': { center: (i) => [{ action: 'table', target: i.tbl, operation: 'setTableAlignment', params: { align: 'center' } }] },
  'table.setCellPadding': { all: (i) => [{ action: 'table', target: i.tbl, operation: 'setCellPadding', params: { padding: 100 } }] },
  'table.setCellTextColor': { cell: (i) => [{ action: 'table', target: i.tbl, operation: 'setCellTextColor', params: { row: 1, col: 1, color: 'FF0000' } }] },
  'table.setKeepTogether': { all: (i) => [{ action: 'table', target: i.tbl, operation: 'setKeepTogether' }] },
  'hyperlink.insert': { link: (i) => [{ action: 'hyperlink', target: i.p[0], text: 'a link', url: 'https://example.com' }] },
  'footnote.insert': { note: (i) => [{ action: 'footnote', anchor: i.p[1], text: 'Footnote text' }] },
  'endnote.insert': { note: (i) => [{ action: 'endnote', anchor: i.p[1], text: 'Endnote text' }] },
  'equation.insert': { latex: (i) => [{ action: 'equation', operation: 'insert', latex: 'x^2+y^2=z^2', anchor: i.p[1], position: 'after' }] },
  'field.insertRef': { ref: (i) => [{ action: 'field', operation: 'insertRef', anchor: i.p[1], kind: 'eq', label: 'gone' }] },
  'field.insertTOC': { toc: (i) => [{ action: 'field', operation: 'insertTOC', anchor: i.p[0], position: 'before' }] },
  'field.insertPageNumber': { page: (i) => [{ action: 'field', operation: 'insertPageNumber', anchor: i.p[1], position: 'after' }] },
  'field.insertWordCount': { count: (i) => [{ action: 'field', operation: 'insertWordCount', anchor: i.p[1], position: 'after' }] },
  callout: { callout: (i) => [{ action: 'callout', text: 'Take note of this', title: 'Tip', anchor: i.p[1], position: 'after' }] },
  coverPage: { cover: () => [{ action: 'coverPage', title: 'A Title', subtitle: 'A subtitle' }] },
  'headerFooter.set': {
    text: () => [{ action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Running head' }],
    alignment: () => [{ action: 'headerFooter', operation: 'set', targetType: 'header', alignment: 'center' }],
    'page-number format': () => [{ action: 'headerFooter', operation: 'set', targetType: 'header', numberFormat: 'lowerRoman' }],
  },
  'headerFooter.remove': { remove: () => [{ action: 'headerFooter', operation: 'remove', targetType: 'header' }] },
  watermark: { text: () => [{ action: 'watermark', text: 'DRAFT' }] },
  'section.merge': { merge: () => [{ action: 'section', operation: 'merge', sectionIndex: 1 }] },
  'equation.replace': { latex: (i) => [{ action: 'equation', operation: 'replace', target: i.p[1], latex: 'a+b=c' }] },
  'image.delete': { picture: () => [{ action: 'image', operation: 'delete', target: 'pic1' }] },
  'image.replace': { picture: () => [{ action: 'image', operation: 'replace', target: 'pic1', fileData: SQUARE_PNG }] },
  'image.setCaption': { picture: () => [{ action: 'image', operation: 'setCaption', target: 'pic1', captionText: 'A caption' }] },
  'image.insert': { picture: (i) => [{ action: 'image', operation: 'insert', anchor: i.p[1], position: 'after', fileData: PNG }] },
  'chart.insert': { column: (i) => [{ action: 'chart', operation: 'insert', anchor: i.p[1], position: 'after', chartType: 'column', title: 'Sales', categories: ['A', 'B'], series: [{ name: 'S1', values: [1, 2] }] }] },
  'section.split': { split: (i) => [{ action: 'section', operation: 'split', target: i.p[1] }] },
  'table.addRow': {
    'after the first row': (i) => [{ action: 'table', target: i.tbl, params: { op: 'addRow', afterIndex: 1, cells: ['x', 'y'] } }],
    'after the last row': (i) => [{ action: 'table', target: i.tbl, params: { op: 'addRow', afterIndex: 2, cells: ['x', 'y'] } }],
  },
  'table.addColumn': {
    'after the first column': (i) => [{ action: 'table', target: i.tbl, params: { op: 'addColumn', afterIndex: 1 } }],
    'at the end': (i) => [{ action: 'table', target: i.tbl, params: { op: 'addColumn' } }],
    'inside a merged header': (i) => [{ action: 'table', target: i.tbl, params: { op: 'addColumn', afterIndex: 1 } }],
  },
  'table.deleteColumn': {
    'the first column': (i) => [{ action: 'table', target: i.tbl, params: { op: 'deleteColumn', index: 1 } }],
    'the last column': (i) => [{ action: 'table', target: i.tbl, params: { op: 'deleteColumn', index: 2 } }],
    'through a merged header': (i) => [{ action: 'table', target: i.tbl, params: { op: 'deleteColumn', index: 1 } }],
  },
  'table.setCaption': {
    above: (i) => [{ action: 'table', target: i.tbl, params: { op: 'setCaption', captionText: 'Table 1: Results' } }],
    below: (i) => [{ action: 'table', target: i.tbl, params: { op: 'setCaption', captionText: 'Table 1: Results', captionPosition: 'below' } }],
  },
  'table.mergeCells': {
    horizontal: (i) => [{ action: 'table', target: i.tbl, params: { op: 'mergeCells', fromRow: 1, fromCol: 1, toRow: 1, toCol: 2 } }],
    vertical: (i) => [{ action: 'table', target: i.tbl, params: { op: 'mergeCells', fromRow: 1, fromCol: 1, toRow: 2, toCol: 1 } }],
    block: (i) => [{ action: 'table', target: i.tbl, params: { op: 'mergeCells', fromRow: 1, fromCol: 1, toRow: 2, toCol: 2 } }],
  },
  'table.splitCell': {
    'plain cell into columns': (i) => [{ action: 'table', target: i.tbl, params: { op: 'splitCell', rowIndex: 1, colIndex: 1, columns: 2 } }],
    'plain cell into rows': (i) => [{ action: 'table', target: i.tbl, params: { op: 'splitCell', rowIndex: 1, colIndex: 1, rows: 2 } }],
  },
  'table.deleteRow': {
    'the first row': (i) => [{ action: 'table', target: i.tbl, params: { op: 'deleteRow', index: 1 } }],
    'the last row': (i) => [{ action: 'table', target: i.tbl, params: { op: 'deleteRow', index: 2 } }],
  },
  'table.updateCell': { updateCell: (i) => [{ action: 'table', target: i.tbl, operation: 'updateCell', params: { row: 1, col: 1, text: 'changed' } }] },
};

/** In the table as tracked, with no case yet: each is a gap to close before row 72 is done. */
/** Edits the table says Word records but ASTra does not record yet: applied, and listed in notTracked (src/tracking-policy.ts). */
const PENDING = new Set<string>(Object.keys(NOT_RECORDED_YET));

describe('the pending list is honest', () => {
  it('names only table entries that are tracked and have no case yet', () => {
    for (const key of PENDING) {
      expect(TRACKING_TABLE[key], `${key} is not in the table`).toBeDefined();
      expect(CASES[key], `${key} has a case: take it off the pending list`).toBeUndefined();
    }
  });
});

describe('the tracking table covers every action', () => {
  it('has an entry for every action and sub-operation of the schema', () => {
    const missing: string[] = [];
    for (const option of OperationSchema.options as unknown as { shape: Record<string, { value?: string; options?: string[]; unwrap?: () => { options?: string[] } }> }[]) {
      const action = option.shape.action.value as string;
      const raw = option.shape.operation as { options?: string[]; unwrap?: () => { options?: string[] } } | undefined;
      const subs = raw?.options ?? raw?.unwrap?.().options;
      if (action === 'table') for (const sub of Object.keys(TABLE_SUBOP_KEYS)) if (!trackingEntryOf({ action, operation: sub })) missing.push(`${action}.${sub}`);
      for (const sub of subs ?? []) if (!trackingEntryOf({ action, operation: sub })) missing.push(`${action}.${sub}`);
      if (!subs && action !== 'table' && !trackingEntryOf({ action })) missing.push(action);
    }
    expect(missing).toEqual([]);
  });
});

describe('every tracked edit is recorded, rejects to the original and accepts to the untracked edit', () => {
  const tracked = Object.entries(TRACKING_TABLE).filter(([, e]) => e.cls === 'content' || e.cls === 'property' || e.cls === 'move').map(([k]) => k);
  for (const key of tracked) {
    if (PENDING.has(key)) continue;
    const variants = CASES[key];
    describe(key, () => {
      it('has a case', () => expect(variants, `no case for ${key}`).toBeDefined());
      for (const [variant, make] of Object.entries(variants ?? {})) {
        it(variant, async () => {
          const where = await ids();
          let operations = make(where);
          // An edit of something that is already in the document starts from a document that has it, made untracked.
          // These variants start from a table whose first row is one merged cell.
          const merged = /merged header/.test(variant) ? [{ action: 'table', target: where.tbl, params: { op: 'mergeCells', fromRow: 1, fromCol: 1, toRow: 1, toCol: 2 } }] : [];
          const setup = [...(SETUP[key]?.(where) ?? []), ...merged];
          const original = setup.length ? (await apply(build(false), setup)).bytes : build(false);
          if (setup.length && key.startsWith('image.')) operations = JSON.parse(JSON.stringify(operations).replaceAll('pic1', await pictureId(original)));
          const untracked = await apply(original, operations);
          expect(untracked.result.success, JSON.stringify(untracked.result.errors)).toBe(true);
          const edited = await apply(setup.length ? withTracking(original) : build(true), operations);
          expect(edited.result.success, JSON.stringify(edited.result.errors)).toBe(true);
          expect(marks(edited.bytes), 'revision marks').toBeGreaterThan(0);
          // The bookmark that a table of contents puts on each heading is not a tracked change (Word does the same).
          const tocBookmark = (d: string): boolean => /_Toc\d+_\d+/.test(d);
          // A header's reference is named after a hash of its content, white space included, so it may change when the part is rebuilt.
          const sameHeaderName = (d: string): boolean => /w:headerReference: attributes|w:footerReference: attributes/.test(d);
          // The body section of a document that got a cover says that it starts on a new page: the default, written out where the cover section was split off.
          const startsOnNewPage = (d: string): boolean => key === 'coverPage' && /w:sectPr\[\d+\]: extra \{"n":"w:type","a":\{"val":"nextPage"\}\}/.test(d);
          const rejected = await resolve(edited.bytes, 'rejectAll');
          expect(contentDifferences(original, rejected, { allowAddedDefinitions: true }).filter((d) => !sameHeaderName(d) && !tocBookmark(d) && !startsOnNewPage(d))).toEqual([]);
          if (key.startsWith('headerFooter')) {
            // What the header says and how it is laid out come back as they were.
            const parts = (b: Buffer) => new AdmZip(b).getEntries().filter((e) => /^word\/(header|footer)\d*\.xml$/.test(e.entryName)).map((e) => e.getData().toString('utf8').replace(/>\s+</g, '><').replace(/^[\s\S]*?<w:(hdr|ftr)[^>]*>/, '')).sort();
            expect(parts(rejected)).toEqual(parts(original));
          }
          const accepted = contentDifferences(untracked.bytes, await resolve(edited.bytes, 'acceptAll'), { allowAddedDefinitions: true });
          // Word marks a new section break as an inserted paragraph of its own, so accepting it leaves one empty paragraph more.
          // A picture is named by the time it was made. Word keeps the table as wide as it was when a deleted column is accepted; the untracked delete narrows it. A block merge that covers the whole table is accepted with its columns joined: the same layout.
          const expected = (d: string): boolean => tocBookmark(d) || startsOnNewPage(d) || ((key === 'section.split' || key === 'section.merge') && /w:pPr|w:sectPr|w:p\[/.test(d)) || (key === 'table.deleteColumn' && /w:tblW: attributes/.test(d)) || (key === 'table.mergeCells' && /w:tblGrid\[0\]\/w:gridCol: attributes/.test(d)) || (key.startsWith('headerFooter') && /w:headerReference: attributes|w:footerReference: attributes/.test(d)) || /docPr: attributes \{"name":"Image_\d+"\}/.test(d);
          expect(accepted.filter((d) => !expected(d))).toEqual([]);
        });
      }
    });
  }
});

describe('edits Word has no revision mark for are applied and reported as not tracked', () => {
  const picture = (i: Ids) => ({ action: 'image', operation: 'insert', anchor: i.p[1], position: 'after', fileData: PNG, id: 'pic1', trackChanges: false });
  /** The setup runs untracked; the last operation is the one under test. */
  const cases: Record<string, (i: Ids) => unknown[]> = {
    'bookmark.insert': (i) => [{ action: 'bookmark', operation: 'insert', target: i.p[0], name: 'mark1' }],
    'field.updateFields': () => [{ action: 'field', operation: 'updateFields' }],
    'field.setLabel': (i) => [{ action: 'field', operation: 'setLabel', anchor: i.p[0], kind: 'sec', label: 'mine' }],
    'field.setNumbering': () => [{ action: 'field', operation: 'setNumbering', equationFormat: '[{n}]' }],
    'comment.insert': (i) => [{ action: 'comment', operation: 'insert', target: i.p[0], text: 'A comment', author: 'Reviewer' }],
    'image.resize': (i) => [picture(i), { action: 'image', operation: 'resize', target: 'pic1', width: 600000, height: 600000 }],
    'image.reposition': (i) => [picture(i), { action: 'image', operation: 'reposition', target: 'pic1', wrapMode: 'square', offsetX: 100000, offsetY: 100000 }],
    'image.setWrap': (i) => [picture(i), { action: 'image', operation: 'setWrap', target: 'pic1', wrapMode: 'square' }],
    'image.setAltText': (i) => [picture(i), { action: 'image', operation: 'setAltText', target: 'pic1', altText: 'A tiny picture' }],
  };
  for (const [key, make] of Object.entries(cases)) {
    for (const how of ['the document setting', 'trackChanges: true on the operation']) {
      it(`${key} with ${how}`, async () => {
        const where = await ids();
        const ops = make(where) as Record<string, unknown>[];
        const explicit = how.startsWith('trackChanges');
        if (explicit) ops[ops.length - 1] = { ...ops[ops.length - 1], trackChanges: true };
        const { result, bytes } = await apply(build(!explicit), ops);
        expect(result.success, JSON.stringify(result.errors)).toBe(true);
        expect(result.notTracked).toEqual([{ operationIndex: ops.length - 1, action: key, reason: expect.stringMatching(/no revision mark in Word|writes no revision mark|has no revision mark/) }]);
        expect(marks(bytes)).toBe(0);
      });
    }
    it(`${key} without tracking is not reported`, async () => {
      const where = await ids();
      const { result } = await apply(build(false), make(where));
      expect(result.success, JSON.stringify(result.errors)).toBe(true);
      expect(result.notTracked).toBeUndefined();
    });
  }
});

describe('edits ASTra does not record yet are applied and reported, never left out silently', () => {
  it('nothing is left unrecorded: every edit with a tracked form records it', () => {
    expect(Object.keys(NOT_RECORDED_YET)).toEqual([]);
  });
});
