/**
 * The reference of every operation: which variants exist, which fields each takes, and a working example of each.
 *
 * One source for every surface that explains operations (`astra batch --schema`, the skill reference, `describe_operation`, the agent toolkit). The list of
 * variants and the fields come from `OperationSchema`, so they cannot drift from what the schema accepts. The examples are written here, next to the schema,
 * and `tests/unit/operation-reference.test.ts` fails when a variant has no example or when an example does not pass the schema.
 */
import { z } from 'zod';
import { OperationSchema } from './operation-schema';
import { TABLE_SUBOP_KEYS } from './operation-params';
import { operationChoices, operationJsonSchema } from './operation-fields';

/** One way to call an action: an `operation` of it, a `type` of insert, or the action itself. */
export interface OperationVariant {
  /** The key of its example: `action`, `action_operation` or `insert_type`. */
  key: string;
  action: string;
  operation?: string;
  type?: string;
}

/** One field of an action. */
export interface OperationField {
  name: string;
  /** For example `string`, `number`, `boolean`, `array`, `object` or `'a' | 'b'`. */
  type: string;
  required: boolean;
  description?: string;
}

/**
 * Insert types that are other operations under another name (`insert` with `type: 'image'` is `image` with `operation: 'insert'`).
 * They have no example of their own.
 */
const INSERT_ALIASES: ReadonlySet<string> = new Set(['image', 'chart']);

type Schema = z.ZodType;

function unwrap(schema: Schema): Schema {
  let current = schema as unknown as { def?: { innerType?: Schema; in?: Schema } };
  for (let i = 0; i < 8; i++) {
    const inner = current.def?.innerType ?? current.def?.in;
    if (!inner) break;
    current = inner as unknown as typeof current;
  }
  return current as unknown as Schema;
}

function enumOptions(schema: Schema | undefined): string[] {
  if (!schema) return [];
  const base = unwrap(schema) as unknown as { options?: unknown[]; def?: { entries?: Record<string, unknown> } };
  if (Array.isArray(base.options)) return base.options.map(String);
  if (base.def?.entries) return Object.keys(base.def.entries);
  return [];
}

function typeLabel(schema: Schema): string {
  const base = unwrap(schema) as unknown as { def: { type: string; options?: Schema[]; values?: unknown[]; element?: Schema }; options?: unknown[] };
  const kind = base.def.type;
  if (kind === 'enum') return enumOptions(base as Schema).map((v) => `'${v}'`).join(' | ');
  if (kind === 'literal') return (base.def.values ?? []).map((v) => `'${String(v)}'`).join(' | ');
  if (kind === 'union') return [...new Set((base.def.options ?? []).map(typeLabel))].join(' | ');
  if (kind === 'array') return base.def.element ? `${typeLabel(base.def.element)}[]` : 'array';
  if (kind === 'record') return 'object';
  if (kind === 'pipe' || kind === 'transform') return 'string';
  return kind;
}

const SCHEMAS = OperationSchema.options as unknown as { shape: Record<string, Schema> }[];

function shapeOf(action: string): Record<string, Schema> | undefined {
  return SCHEMAS.find((o) => (o.shape['action'] as unknown as { def: { values: string[] } }).def.values[0] === action)?.shape;
}

/** Every variant that the schema accepts, in schema order. */
export function operationVariants(): OperationVariant[] {
  const out: OperationVariant[] = [];
  for (const option of SCHEMAS) {
    const action = (option.shape['action'] as unknown as { def: { values: string[] } }).def.values[0];
    if (action === 'insert') {
      for (const type of enumOptions(option.shape['type'])) if (!INSERT_ALIASES.has(type)) out.push({ key: `insert_${type}`, action, type });
      continue;
    }
    const operations = enumOptions(option.shape['operation']);
    if (operations.length === 0) out.push({ key: action, action });
    else for (const operation of operations) out.push({ key: `${action}_${operation}`, action, operation });
  }
  return out;
}

/** The fields of an action. With `operation` on a table, only the fields that table operation reads. */
export function operationFields(action: string, operation?: string): OperationField[] {
  const shape = shapeOf(action);
  if (!shape) return [];
  const only = action === 'table' && operation ? TABLE_SUBOP_KEYS[operation] : undefined;
  const fields: OperationField[] = [];
  for (const [name, schema] of Object.entries(shape)) {
    if (name === 'params' || name === 'expectedVersion') continue;
    if (only && !['action', 'operation', 'target', 'trackChanges', 'author', 'date'].includes(name) && !only.includes(name)) continue;
    const description = (schema as unknown as { description?: string }).description;
    fields.push({ name, type: typeLabel(schema), required: !(schema as unknown as { isOptional(): boolean }).isOptional(), ...(description ? { description } : {}) });
  }
  return fields;
}

const ID = '<nodeId>';
const TABLE = '<tableNodeId>';

/** A working example of each variant. A value like `<nodeId>` stands for an id that `inspect_document` gives. */
const EXAMPLES: Readonly<Record<string, Record<string, unknown>>> = {
  insert_paragraph: { action: 'insert', type: 'paragraph', anchor: ID, position: 'after', text: 'New paragraph' },
  insert_pageBreak: { action: 'insert', type: 'pageBreak', anchor: ID, position: 'after' },
  insert_sectionBreak: { action: 'insert', type: 'sectionBreak', anchor: ID, position: 'after', breakType: 'nextPage' },
  insert_table: { action: 'insert', type: 'table', anchor: ID, position: 'after', headers: ['A', 'B'], rows: [['1', '2']] },
  insert_xml: { action: 'insert', type: 'xml', anchor: ID, position: 'after', xml: '<w:p><w:r><w:t>Raw paragraph</w:t></w:r></w:p>' },
  insert_divider: { action: 'insert', type: 'divider', anchor: ID, position: 'after' },
  insert_horizontalRule: { action: 'insert', type: 'horizontalRule', anchor: ID, position: 'after' },
  replace: { action: 'replace', target: ID, text: 'New text' },
  delete: { action: 'delete', target: ID },
  style: { action: 'style', target: ID, bold: true },
  clearFormat: { action: 'clearFormat', target: ID },
  move: { action: 'move', target: ID, anchor: '<otherNodeId>', position: 'after' },
  table_updateCell: { action: 'table', operation: 'updateCell', target: TABLE, rowIndex: 1, colIndex: 1, text: 'Cell' },
  table_setCaption: { action: 'table', operation: 'setCaption', target: TABLE, captionText: 'Table 1: Results', captionPosition: 'above' },
  table_addRow: { action: 'table', operation: 'addRow', target: TABLE, afterIndex: 1, cells: ['a', 'b'] },
  table_deleteRow: { action: 'table', operation: 'deleteRow', target: TABLE, index: 2 },
  table_addColumn: { action: 'table', operation: 'addColumn', target: TABLE, afterIndex: 1 },
  table_deleteColumn: { action: 'table', operation: 'deleteColumn', target: TABLE, index: 2 },
  table_mergeCells: { action: 'table', operation: 'mergeCells', target: TABLE, fromRow: 1, fromCol: 1, toRow: 1, toCol: 2 },
  table_splitCell: { action: 'table', operation: 'splitCell', target: TABLE, rowIndex: 1, colIndex: 1, columns: 2 },
  table_setBorder: { action: 'table', operation: 'setBorder', target: TABLE, border: 'all', sz: 8, color: '1F2937' },
  table_setShading: { action: 'table', operation: 'setShading', target: TABLE, headerFill: '1E3A8A', zebra: true },
  table_setColumnWidths: { action: 'table', operation: 'setColumnWidths', target: TABLE, widths: [3000, 3000] },
  table_setColumnWidth: { action: 'table', operation: 'setColumnWidth', target: TABLE, colIndex: 1, width: 3000 },
  table_setHeaderRepeat: { action: 'table', operation: 'setHeaderRepeat', target: TABLE, rowIndex: 1 },
  table_setCantSplit: { action: 'table', operation: 'setCantSplit', target: TABLE },
  table_setVerticalAlign: { action: 'table', operation: 'setVerticalAlign', target: TABLE, rowIndex: 1, colIndex: 1, vAlign: 'center' },
  table_setCellShading: { action: 'table', operation: 'setCellShading', target: TABLE, rowIndex: 1, colIndex: 1, fill: 'FFF2CC' },
  table_setRowHeight: { action: 'table', operation: 'setRowHeight', target: TABLE, rowIndex: 1, height: 400, rule: 'atLeast' },
  table_setRowHeights: { action: 'table', operation: 'setRowHeights', target: TABLE, heightIn: 0.4, rule: 'atLeast' },
  table_setTableWidth: { action: 'table', operation: 'setTableWidth', target: TABLE, width: 'page' },
  table_setCellAlignment: { action: 'table', operation: 'setCellAlignment', target: TABLE, rowIndex: 1, colIndex: 2, align: 'right' },
  table_setTableAlignment: { action: 'table', operation: 'setTableAlignment', target: TABLE, align: 'center' },
  table_setCellPadding: { action: 'table', operation: 'setCellPadding', target: TABLE, padding: 100 },
  table_setCellTextColor: { action: 'table', operation: 'setCellTextColor', target: TABLE, rowIndex: 1, colIndex: 1, color: 'C00000' },
  table_setKeepTogether: { action: 'table', operation: 'setKeepTogether', target: TABLE },
  section_setColumns: { action: 'section', operation: 'setColumns', columns: 2, spacing: 720 },
  section_split: { action: 'section', operation: 'split', target: ID },
  section_merge: { action: 'section', operation: 'merge', sectionIndex: 1 },
  pageSetup: { action: 'pageSetup', orientation: 'landscape', paperSize: 'A4', margins: '20mm' },
  namedStyle_apply: { action: 'namedStyle', operation: 'apply', styleName: 'Heading1', target: ID },
  namedStyle_create: { action: 'namedStyle', operation: 'create', styleName: 'Pull Quote', basedOn: 'Normal', properties: { italic: true, color: '7A1F3D', fontSize: '14pt', alignment: 'center', indentLeft: '36pt' } },
  namedStyle_modify: { action: 'namedStyle', operation: 'modify', styleName: 'Heading 1', properties: { color: '112233', spacingAfter: '18pt' } },
  field_insertTOC: { action: 'field', operation: 'insertTOC', anchor: ID, position: 'after', title: 'Contents', levels: 3 },
  field_insertPageNumber: { action: 'field', operation: 'insertPageNumber', target: 'footer' },
  field_insertWordCount: { action: 'field', operation: 'insertWordCount', anchor: ID, position: 'after' },
  field_insertRef: { action: 'field', operation: 'insertRef', anchor: ID, kind: 'eq', label: 'softmax', format: 'bracketed' },
  field_setLabel: { action: 'field', operation: 'setLabel', anchor: ID, kind: 'sec', label: 'model' },
  field_setNumbering: { action: 'field', operation: 'setNumbering', equationFormat: '[{n}]' },
  field_updateFields: { action: 'field', operation: 'updateFields' },
  equation_insert: { action: 'equation', operation: 'insert', anchor: ID, position: 'after', latex: 'E = mc^2' },
  equation_replace: { action: 'equation', operation: 'replace', target: '<equationNodeId>', latex: 'a^2 + b^2 = c^2' },
  list_create: { action: 'list', operation: 'create', target: ID, listType: 'bullet' },
  list_continue: { action: 'list', operation: 'continue', target: ID, previousNodeId: '<listNodeId>' },
  list_changeLevel: { action: 'list', operation: 'changeLevel', target: ID, delta: 1 },
  list_setMarker: { action: 'list', operation: 'setMarker', target: ID, markerColor: '000000', markerSize: '12pt' },
  list_remove: { action: 'list', operation: 'remove', target: ID },
  headerFooter_set: { action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'Confidential', alignment: 'center' },
  headerFooter_place: { action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Surname / {title} / {page}', alignment: 'right', placeholder: { name: 'surname' }, match: 'Surname' },
  headerFooter_remove: { action: 'headerFooter', operation: 'remove', targetType: 'header', pageType: 'default' },
  chart_insert: { action: 'chart', operation: 'insert', anchor: ID, chartType: 'column', title: 'Quarterly revenue', categories: ['Q1', 'Q2'], series: [{ name: 'Revenue', values: [10, 20] }] },
  chart_update: { action: 'chart', operation: 'update', target: '<chartNodeId>', title: 'Quarterly revenue (revised)', categories: ['Q1', 'Q2'], series: [{ name: 'Revenue', values: [12, 22] }] },
  chart_updateView3D: { action: 'chart', operation: 'updateView3D', target: '<chartNodeId>', view3D: { rotX: 15, rotY: 20 } },
  image_insert: { action: 'image', operation: 'insert', anchor: ID, filePath: 'logo.png', width: 2743200, height: 1828800, altText: 'Company logo' },
  image_replace: { action: 'image', operation: 'replace', target: '<imageNodeId>', filePath: 'logo.png' },
  image_resize: { action: 'image', operation: 'resize', target: '<imageNodeId>', width: 1828800, height: 1371600 },
  image_reposition: { action: 'image', operation: 'reposition', target: '<imageNodeId>', x: 'right', y: 'top', relativeTo: 'margin' },
  image_setWrap: { action: 'image', operation: 'setWrap', target: '<imageNodeId>', wrapMode: 'topAndBottom' },
  image_setCaption: { action: 'image', operation: 'setCaption', target: '<imageNodeId>', captionText: 'Figure 1: Layout' },
  image_delete: { action: 'image', operation: 'delete', target: '<imageNodeId>' },
  image_setAltText: { action: 'image', operation: 'setAltText', target: '<imageNodeId>', altText: 'Company logo' },
  callout: { action: 'callout', anchor: ID, position: 'after', theme: 'amber', title: 'Field note', text: 'Callout body' },
  footnote_insert: { action: 'footnote', operation: 'insert', anchor: ID, text: 'Note text' },
  endnote_insert: { action: 'endnote', operation: 'insert', anchor: ID, text: 'Note text' },
  watermark: { action: 'watermark', text: 'DRAFT', color: 'C0C0C0', opacity: 0.5, rotation: 315 },
  pageBorder: { action: 'pageBorder', style: 'single', sz: 8, color: '1F2937', marginOffset: 'page' },
  coverPage: { action: 'coverPage', template: 'proposal', title: 'Annual report', subtitle: 'Fiscal year 2026', client: 'Example Corp', author: 'A. Writer', date: '2 November 2026' },
  hyperlink_insert: { action: 'hyperlink', operation: 'insert', target: ID, text: 'Project page', url: 'https://example.com' },
  bookmark_insert: { action: 'bookmark', operation: 'insert', target: ID, name: 'intro' },
  comment_insert: { action: 'comment', operation: 'insert', target: ID, text: 'Review note' },
  comment_reply: { action: 'comment', operation: 'reply', target: '<commentId>', text: 'Agreed' },
  comment_resolve: { action: 'comment', operation: 'resolve', target: '<commentId>' },
  comment_unresolve: { action: 'comment', operation: 'unresolve', target: '<commentId>' },
  comment_delete: { action: 'comment', operation: 'delete', target: '<commentId>' },
  trackedChange_insert: { action: 'trackedChange', operation: 'insert', target: ID, text: 'Added text', author: 'Reviewer' },
  trackedChange_delete: { action: 'trackedChange', operation: 'delete', target: ID, text: 'Words to delete', author: 'Reviewer' },
  trackedChange_accept: { action: 'trackedChange', operation: 'accept', ids: [1] },
  trackedChange_reject: { action: 'trackedChange', operation: 'reject', ids: [1] },
  trackedChange_acceptAll: { action: 'trackedChange', operation: 'acceptAll' },
  trackedChange_rejectAll: { action: 'trackedChange', operation: 'rejectAll' },
  fill: { action: 'fill', values: { client: 'Acme', date: '12 December 2026' } },
  metadata_setProperties: { action: 'metadata', operation: 'setProperties', title: 'Quarterly report', creator: 'A. Writer' },
};

/** Further examples of a variant that show a different way to use it. They are not required, and each must pass the schema. */
const EXTRA_EXAMPLES: Readonly<Record<string, Record<string, unknown>>> = {
  replace_find: { action: 'replace', target: ID, find: 'old words', occurrence: 1, text: 'new words' },
  replace_document: { action: 'replace', target: 'document', find: 'Acme', all: true, matchCase: false, text: 'Globex' },
  style_spacing: { action: 'style', target: ID, alignment: 'center', spacingBefore: 240, spacingAfter: 120, lineSpacing: 360, indentLeft: 720 },
};

/** The example of a variant, by its key. */
export function operationExample(key: string): Record<string, unknown> | undefined {
  return EXAMPLES[key] ?? EXTRA_EXAMPLES[key];
}

/** All the examples by key: one for each variant, then the extra ones. */
export function operationExamples(): Record<string, Record<string, unknown>> {
  return { ...EXAMPLES, ...EXTRA_EXAMPLES };
}

/** The keys of every example that is not the example of a variant. */
export function operationExampleKeys(): string[] {
  return Object.keys({ ...EXAMPLES, ...EXTRA_EXAMPLES });
}

/**
 * The rules of an action that the schema cannot say: units, themes, ids and how a selector works. `describe_operation` returns them as `notes`, so the
 * description of `execute_batch` does not carry them for every action in every conversation.
 */
const ACTION_NOTES: Readonly<Record<string, readonly string[]>> = {
  trackedChange: [
    'accept and reject select by ids (any id of a change selects the whole change, as Word does), by author, or by target (only the revisions inside that node).',
    'The result reports revisionResolution, and revisionsUnresolved with revisionsRemedy when some remain.',
  ],
  comment: ['resolve, unresolve and delete take the comment id as 3 or comment:3.'],
  namedStyle: [
    'apply on a table id puts a table style on it and clears lines and shading set on its cells, so the style shows. Booktabs is built in (a heavy line above and below, a light one under the header row); insert table takes it as tableStyle too.',
    'create with kind "table" takes properties for the text, tableBorders, headerRow and bandFill.',
  ],
  insert: ['A client `id` is accepted (insert, equation, footnote, chart and image accept it; other operations reject it).', 'A table from type:"table" repeats its header row across pages.', 'A cell of headers or rows may be a list of texts, one paragraph each. anchor may be a cell address (tableId:r1c2) to add a paragraph or a table inside that cell.', 'Table look: tableStyle, widths, columnAlign (one per column) and borders:"none". The header row is bold unless headerBold is false.', 'In a cell \\\\(...\\\\) is a formula (LaTeX); $...$ stays text. A paragraph insert and replace write those signs as typed: for a formula in a sentence use compose_document.', 'color and spacingBefore/After set the look of a divider only; format a paragraph with a style operation on its id.'],
  equation: ['A client `id` is accepted.', 'mode "plain" keeps the text as written; "auto" and "latex" read it as LaTeX.', 'LaTeX covers what papers use: \\frac, \\binom, \\sqrt, sums, \\left..\\right and norms, matrices, cases, aligned, \\underbrace, \\mathbb, \\mathcal, \\mathbf. A construct with no Word form is refused by name.', 'number: "auto" numbers the equation as a Word field, "auto-sub" letters the lines of an aligned block (3a, 3b), other text is the number as written (A.1). label names it for field insertRef and also numbers it. numberSide puts the number left or right (default).'],
  field: ['insertPageNumber in a header or footer writes "Page X of Y"; in the body it writes the number alone. For other words use headerFooter with {page} and {pages}.', 'setLabel names a heading (kind sec), a paragraph (page), a footnote mark (fn), a numbered caption (fig, tab) or a numbered equation (eq). Equations, captions (setCaption) and footnote inserts also take label.', 'insertRef writes a Word cross-reference to a label (a section without a heading number shows the heading text): format number (default), bracketed, full ("Figure 2"), page, or mark (footnotes, their default). offset places it in the paragraph; a table cell address is a paragraph too.', 'Numbers and references follow the document: they are computed again when a batch adds, moves or deletes what they count. Deleting something cited is refused unless the delete says references: "convert-to-text" or "remove".', 'setNumbering: equationFormat such as ({n}), [{n}] or ({chapter}.{n}) (needs numbered Heading 1), restart, and prefixes for full references. Page numbers are estimates until Word updates fields (F9, or printing).'],
  footnote: ['A client `id` is accepted.', 'anchor is a paragraph or a table cell (t_3F2A9C1B:r2c1).', 'text is written as it is given. For a formula or bold words in a note, write the note with compose ([^1] and [^1]: ...).', 'To change the text of a note later, search for words of it: replace, style, namedStyle and clearFormat take the [paragraph: <id>] that search prints.'],
  chart: ['A client `id` is accepted.'],
  table: [
    'updateCell, addRow and setCaption read the inline marks of insert table: **bold**, *italic*, ~~strike~~, `code`, links, <sup>, <sub>, <u> and \\(formula\\). Write \\* or \\_ for the character itself. Text without marks keeps the formatting of the text that stays.',
    'setCellShading, setCellTextColor, setCellAlignment and setVerticalAlign also take a row, a column or a block of cells as the target: t_3F2A9C1B:r2, t_3F2A9C1B:c3 or t_3F2A9C1B:r2c1-r5c3. With match (and regex) they change only the cells whose text holds it.',
    'addRow gives each new cell the look of the cell above it (bold, colour, size).',
    'mergeCells keeps the text of every cell, one paragraph each, and warns; run updateCell on the first cell to show one text.',
    'setTableWidth width "text" or "column" is the width of the text column the table stands in.',
    'setCaption with label numbers the caption by a field, in document order: a number typed in captionText is replaced.',
  ],
  list: ['start is the number of the first item ("6.3" for a heading inside chapter 6). As in Word, that level starts there again after a new level above it.', 'continue on a heading list puts a heading at its own heading level.'],
  style: ['target may be a table, or a row, column or block of its cells: t_3F2A9C1B:r2, t_3F2A9C1B:c3, t_3F2A9C1B:r2c1-r5c3 (table:2:r1 by number).', 'lineSpacing is 240ths of a line, or a height such as "12pt" (exact; lineRule atLeast for a least height).', 'With regex:true, match is a regular expression; with a table or cells as target it is looked for in every cell (matchAll for every occurrence).', 'fill is the paragraph background; caps, smallCaps and letterSpacing apply to letters; tabStops replaces the tab stops of the paragraph.', 'With `match` the style applies to that text only (a word-level span; runs are split). matchAll styles every occurrence and matchCase:false ignores case. A match that is not there fails with E_NOT_FOUND.', 'placeholder: true, or {"name":"client"}, makes the words of match (or the paragraph) a placeholder that fill replaces.', 'With `match`, borderBox and fill go on the words (a box around them); alignment, spacing, indents and one side of a border go to the paragraph that holds them.'],
  replace: ['With `find` (plus occurrence or all) only that text changes. The target may be a cell, a table id or "document", which is the body, headers, footers, footnotes and endnotes, as Replace All in Word.'],
  image: [
    'insert takes fileData (base64) or filePath (read from allowedDir, else the folder of the open document).',
    'width and height are EMU (914400 per inch, 12700 per point, 9525 per pixel at 96 dpi) or a length such as "20mm"; width also takes "text", "page" or a percentage. Give one and the other follows the aspect ratio.',
  ],
  callout: ['theme is one of indigo, emerald, amber, slate, rose.'],
  section: ['setColumns takes columns (1-12), spacing and separator; split and merge take no more.'],
  pageSetup: [
    'paperSize is A4, Letter, Legal, A3, A5, B5, a size such as "148x210mm", or {width,height}. margins is "25mm" or {top,bottom,left,right,header,footer,gutter}.',
    'Lengths are in twips or a string with a unit ("25mm", "1in"). sectionIndex counts from 1, or target is a paragraph id in the section; leave both out for all sections.',
    "pageNumberStart is a section's first page number, or 'continue'; it needs sectionIndex or target when there are several sections.",
  ],
  fill: [
    'values maps a placeholder name to its text: the slot, the whole label or its first words. name@<id> picks one place.',
    'A name in several places needs all:true. An unknown name is refused with the names there are, and then nothing is filled.',
  ],
  headerFooter: ['{title}, {page}, {pages} and {date} in text become live fields.', 'Without sectionIndex it writes every section except a full-bleed cover (pageType first: section 1). With sectionIndex it writes one section; later sections without their own show it too.', 'A tab splits the text into left and right, or left, centre and right.', "pageType 'even' switches on different odd and even pages for the whole document: the default header and footer then show on odd pages only.", 'placeholder (true, or {"name"}) with match makes those words of the text a place that fill takes; without match, all the text.'],
};

/** What `describe_operation` answers for one action: its operations and types, the JSON Schema of every field, and the examples. The MCP tool and the agent toolkit return this. */
export function describeOperation(action: string): Record<string, unknown> {
  const examples = Object.fromEntries(Object.entries(operationExamples()).filter(([key]) => key === action || key.startsWith(`${action}_`)));
  const operations = operationChoices(action, 'operation');
  const types = operationChoices(action, 'type');
  return {
    ok: true as const,
    action,
    ...(operations ? { operations } : {}),
    ...(types ? { types } : {}),
    schema: operationJsonSchema(action),
    ...(ACTION_NOTES[action] ? { notes: ACTION_NOTES[action] } : {}),
    examples,
  };
}

interface FieldSchema {
  $ref?: string;
  type?: string | string[];
  const?: unknown;
  enum?: unknown[];
  description?: string;
  anyOf?: FieldSchema[];
  allOf?: FieldSchema[];
  items?: FieldSchema;
  properties?: Record<string, FieldSchema>;
  required?: string[];
  definitions?: Record<string, FieldSchema>;
}

/** The kind of value a field takes, in words, and the first description found on the way to it. */
function fieldKind(node: FieldSchema, definitions: Record<string, FieldSchema>, depth = 0): { kind: string; description?: string } {
  if (depth > 12) return { kind: 'value' };
  if (node.$ref) return fieldKind(definitions[node.$ref.split('/').pop() as string] ?? {}, definitions, depth + 1);
  if (node.allOf?.length) {
    const inner = fieldKind(node.allOf[0], definitions, depth + 1);
    return { kind: inner.kind, description: node.description ?? inner.description };
  }
  if (node.enum) return { kind: node.enum.map((v) => String(v)).join(' | '), description: node.description };
  if (node.const !== undefined) return { kind: String(node.const), description: node.description };
  if (node.anyOf) {
    const choices = node.anyOf.map((choice) => fieldKind(choice, definitions, depth + 1));
    return { kind: [...new Set(choices.map((c) => c.kind))].join(' | '), description: node.description ?? choices.find((c) => c.description)?.description };
  }
  if (node.type === 'array') {
    const item = fieldKind(node.items ?? {}, definitions, depth + 1).kind;
    return { kind: `list of ${item.includes(' | ') ? `(${item})` : item}`, description: node.description };
  }
  if (node.type === 'object' && node.properties) return { kind: `{${Object.keys(node.properties).join(', ')}}`, description: node.description };
  const kinds: Record<string, string> = { string: 'text', integer: 'whole number', number: 'number', boolean: 'true | false', object: 'object' };
  return { kind: [node.type ?? []].flat().map((type) => kinds[type] ?? 'value').join(' | ') || 'value', description: node.description };
}

const ADDRESSES = [
  "  end, start          the last or first block of the document (anchor of an insert)",
  '  <nodeId>            a paragraph, table or picture, as inspect lists it',
  '  <tableId>:r2c3      the cell in row 2, column 3 (rows and columns count from 1)',
  '  <tableId>:r2c3:p2   the second paragraph of that cell',
  '  <tableId>:r2  :c3  :r2c1-r5c3   a row, a column or a block of cells (style, and the cell look operations of table)',
  '  table:2             the second table of the body; header.table:1 and footer.table:1 in a header or footer',
  '  sectionIndex        sections count from 1',
];

/**
 * What a person reads about one action: its keys, an example of each of its operations, and how things are addressed. It is made from the
 * schema that checks the operations. `undefined` when there is no such action.
 */
export function operationHelp(action: string): string | undefined {
  const schema = operationJsonSchema(action) as FieldSchema | undefined;
  if (!schema?.properties) return undefined;
  const required = new Set(schema.required ?? []);
  const keys = Object.entries(schema.properties).filter(([key]) => key !== 'action' && key !== 'params' && key !== 'op');
  const width = Math.max(...keys.map(([key]) => key.length)) + 2;
  const lines = keys.map(([key, field]) => {
    const { kind, description } = fieldKind(field, schema.definitions ?? {});
    // A description that lists what each operation reads is one entry to a line.
    const said = description?.replace(/:? (?=\w+\([a-zA-Z,]+\))/, `:\n${' '.repeat(width + 4)}`).replace(/\); (?=\w)/g, `)\n${' '.repeat(width + 4)}`);
    return `  ${key.padEnd(width)}${required.has(key) ? '(required) ' : ''}${kind}${said ? `. ${said}` : ''}`;
  });
  const examples = Object.entries(operationExamples()).filter(([key]) => key === action || key.startsWith(`${action}_`));
  return [
    `Operation "${action}"`,
    ...(ACTION_NOTES[action] ? ['', ...ACTION_NOTES[action].map((note) => `  ${note}`)] : []),
    '',
    'Keys:',
    ...lines,
    '',
    'Examples (each is one item of {"operations":[...]}):',
    ...examples.map(([, example]) => `  ${JSON.stringify(example)}`),
    '',
    'Addresses (an id in angle brackets stands for a real one):',
    ...ADDRESSES,
  ].join('\n');
}
