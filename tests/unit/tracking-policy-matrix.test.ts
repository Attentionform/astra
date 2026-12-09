/**
 * Row 72: with Track Changes on, every edit that Word records is recorded. One table (src/tracking-policy.ts) says
 * what each action and sub-operation gets; this test checks it against the behaviour, edit by edit:
 *   - the output has revision marks,
 *   - Reject All gives the same content as the original,
 *   - Accept All gives the same content as the untracked edit.
 * Edits Word has no mark for are applied and reported in `notTracked`. An edit that is not in the table, or that the
 * table says is tracked but has no case here, fails. Table structure operations are PENDING until M5 empties that list.
 */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, createBlankDocxBuffer } from '@attentionform/astra-engine';
import { OperationSchema } from '../../packages/engine/src/operation-schema';
import { TRACKING_TABLE, trackingEntryOf } from '../../packages/engine/src/tracking-policy';
import { contentDifferences } from '../helpers/same-content';
import { TABLE_SUBOP_KEYS } from '../../packages/engine/src/operation-params';

const P = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${P(text)}</w:tc>`;
const BODY =
  P('Alpha first paragraph with some words') +
  P('Beta second paragraph to edit') +
  P('Gamma third paragraph to move') +
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>` +
  `<w:tr>${cell('r1c1')}${cell('r1c2')}</w:tr><w:tr>${cell('r2c1')}${cell('r2c2')}</w:tr></w:tbl>` +
  P('Delta last paragraph');

function build(tracking: boolean): Buffer {
  const zip = new AdmZip(createBlankDocxBuffer('blank'));
  zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace(/<w:body>[\s\S]*?(<w:sectPr)/, `<w:body>${BODY}$1`)));
  let settings = zip.readAsText('word/settings.xml').replace(/<w:trackRevisions[^>]*\/>/, '');
  if (tracking) settings = settings.replace(/(<w:zoom[^>]*\/>)/, '$1<w:trackRevisions/>');
  zip.updateFile('word/settings.xml', Buffer.from(settings));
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
  delete: {
    paragraph: (i) => [{ action: 'delete', target: i.p[2] }],
    'two paragraphs': (i) => [{ action: 'delete', target: [i.p[0], i.p[1]] }],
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
    margins: () => [{ action: 'pageSetup', margins: { top: 1, bottom: 1, left: 1, right: 1 } }],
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
  'table.updateCell': { updateCell: (i) => [{ action: 'table', target: i.tbl, operation: 'updateCell', params: { row: 1, col: 1, text: 'changed' } }] },
};

/** In the table as tracked, with no case yet: each is a gap to close before row 72 is done. */
const PENDING = new Set<string>([
  // Table structure: M5 (row and cell marks).
  'table.setCaption', 'table.addRow', 'table.deleteRow', 'table.addColumn', 'table.deleteColumn', 'table.mergeCells', 'table.splitCell',
  // M4, second build step and Word checks still to do.
  'section.split', 'section.merge', 'field.insertTOC', 'field.insertPageNumber', 'field.insertWordCount', 'field.updateFields',
  'equation.insert', 'equation.replace', 'headerFooter.set', 'headerFooter.remove', 'chart.insert', 'chart.update', 'chart.updateView3D',
  'image.insert', 'image.resize', 'image.reposition', 'image.setWrap', 'image.setCaption', 'image.delete', 'image.setAltText',
  'callout', 'footnote.insert', 'endnote.insert', 'watermark', 'coverPage', 'hyperlink.insert', 'trackedChange.insert', 'trackedChange.delete',
]);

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
          const operations = make(where);
          const original = build(false);
          const untracked = await apply(original, operations);
          expect(untracked.result.success, JSON.stringify(untracked.result.errors)).toBe(true);
          const edited = await apply(build(true), operations);
          expect(edited.result.success, JSON.stringify(edited.result.errors)).toBe(true);
          expect(marks(edited.bytes), 'revision marks').toBeGreaterThan(0);
          expect(contentDifferences(original, await resolve(edited.bytes, 'rejectAll'), { allowAddedDefinitions: true })).toEqual([]);
          expect(contentDifferences(untracked.bytes, await resolve(edited.bytes, 'acceptAll'), { allowAddedDefinitions: true })).toEqual([]);
        });
      }
    });
  }
});

describe('edits Word has no revision mark for are applied and reported as not tracked', () => {
  const cases: Record<string, (i: Ids) => unknown> = {
    'bookmark.insert': (i) => ({ action: 'bookmark', operation: 'insert', target: i.p[0], name: 'mark1' }),
    'comment.insert': (i) => ({ action: 'comment', operation: 'insert', target: i.p[0], text: 'A comment', author: 'Reviewer' }),
  };
  for (const [key, make] of Object.entries(cases)) {
    for (const how of ['the document setting', 'trackChanges: true on the operation']) {
      it(`${key} with ${how}`, async () => {
        const where = await ids();
        const op = make(where) as Record<string, unknown>;
        const explicit = how.startsWith('trackChanges');
        const { result, bytes } = await apply(build(!explicit), [explicit ? { ...op, trackChanges: true } : op]);
        expect(result.success, JSON.stringify(result.errors)).toBe(true);
        expect(result.notTracked).toEqual([{ operationIndex: 0, action: key, reason: expect.stringMatching(/no revision mark in Word/) }]);
        expect(marks(bytes)).toBe(0);
      });
    }
    it(`${key} without tracking is not reported`, async () => {
      const where = await ids();
      const { result } = await apply(build(false), [make(where)]);
      expect(result.success, JSON.stringify(result.errors)).toBe(true);
      expect(result.notTracked).toBeUndefined();
    });
  }
});
