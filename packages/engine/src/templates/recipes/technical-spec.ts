import type { Operation } from '../../operation-schema';
import type { Recipe } from './run';
import { DESIGN } from '../themes';

const CONTROL = [
  [['Version', '[Version]', 'version'], ['Status', '[Draft, review or approved]', 'status']],
  [['Owner', '[Owner]', 'owner'], ['Last updated', '[Date]', 'last_updated']],
] as const;
const PARAMETERS = [['name', '[name]'], ['type', '[type]'], ['required', '[yes or no]'], ['description', '[Description]']] as const;
const ERRORS = [['code', '[Code]'], ['name', '[Name]'], ['meaning', '[Meaning and remedy]']] as const;
const CHANGES = [['version', '[Version]'], ['date', '[Date]'], ['text', '[Change]']] as const;

/** The technical specification: a reference line, the title and subtitle, the control details between two rules, then the sections of the service. */
export const technicalSpec: Recipe = ({ theme, blank }) => {
  const paragraph = (id: string, text: string, styleName: string, more: Record<string, unknown> = {}): Operation[] => [
    { action: 'insert', type: 'paragraph', anchor: 'end', text, id, ...more } as Operation,
    { action: 'namedStyle', operation: 'apply', styleName, target: id } as Operation,
  ];
  const hint = (id: string, text: string, styleName: string): Operation[] => paragraph(id, text, styleName, { placeholder: { name: id } });
  const cell = (target: string, properties: Record<string, unknown>, more: Record<string, unknown> = {}): Operation => ({ action: 'style', target, properties, ...more }) as Operation;
  const grid = (id: string, headers: readonly string[], widths: string[], row: ReadonlyArray<readonly [string, string]>, prefix: string): Operation[] => [
    { action: 'insert', type: 'table', anchor: 'end', id, tableStyle: 'AstraTable', widths, headers: [...headers], rows: [row.map(([, text]) => text)] },
    { action: 'table', operation: 'setCantSplit', target: id },
    ...row.map(([name], c): Operation => cell(`${id}:r2c${c + 1}`, {}, { placeholder: { name: `${prefix}${name}` } })),
  ];
  return [
    // The reference line, with a bar of the accent colour at its left.
    ...paragraph('reference', '[SPEC-000]', 'NoSpacing', { placeholder: { name: 'spec_id' } }),
    cell('reference', { fontSize: '9pt', color: theme.colors.accent, borderLeft: { style: 'single', sz: 48, space: 6, color: theme.colors.accent }, indentLeft: '8pt', spacingAfter: '6pt' }),
    ...paragraph('title', '[Service name]', 'DocumentTitle', { placeholder: { name: 'title' } }),
    ...paragraph('subtitle', '[Subtitle: what this specification covers]', 'Subtitle', { placeholder: { name: 'subtitle' } }),
    {
      action: 'insert', type: 'table', anchor: 'end', id: 'control', widths: ['15%', '33%', '19%', '33%'], borders: 'none',
      rows: CONTROL.map((row) => row.flatMap(([label, value]) => [label, value])),
    },
    { action: 'table', operation: 'setBorder', target: 'control', rowIndex: 1, border: 'top', sz: 12, color: theme.colors.ink },
    { action: 'table', operation: 'setBorder', target: 'control', rowIndex: 1, border: 'bottom', sz: 4, color: theme.colors.ink },
    { action: 'table', operation: 'setBorder', target: 'control', rowIndex: 2, border: 'bottom', sz: 4, color: theme.colors.rule },
    { action: 'table', operation: 'setCellPadding', target: 'control', padding: 80 },
    ...CONTROL.flatMap((row, r) =>
      row.flatMap(([, , name], i): Operation[] => [
        { action: 'namedStyle', operation: 'apply', styleName: 'CoverLabel', target: `control:r${r + 1}c${i * 2 + 1}` } as Operation,
        cell(`control:r${r + 1}c${i * 2 + 2}`, { fontSize: '9.5pt' }, { placeholder: { name } }),
      ]),
    ),

    ...paragraph('overview', 'Overview', 'Heading1'),
    { action: 'bookmark', target: 'overview', name: 'astra_body_start', at: 'start' },
    ...hint('overview_text', '[What the service does, who uses it and what it does not cover.]', 'BodyText'),
    ...paragraph('authentication', 'Authentication', 'Heading1'),
    ...hint('authentication_text', '[How a client proves who it is, and what each credential may do.]', 'BodyText'),
    ...paragraph('endpoints', 'Endpoints', 'Heading1'),
    ...paragraph('endpoint', '[Method] [Path]', 'Heading2'),
    // The tint does not follow the look of a guide: a sample body reads the same with any guide, so that an edit to it can be told from the guide.
    cell('endpoint', { fill: DESIGN.colors.wash }),
    cell('endpoint', {}, { match: '[Method]', placeholder: { name: 'method' } }),
    cell('endpoint', {}, { match: '[Path]', placeholder: { name: 'path' } }),
    ...hint('endpoint_text', '[What the endpoint does.]', 'BodyText'),
    cell('endpoint_text', { keepWithNext: true }),
    ...paragraph('parameters_caption', 'Table 1. Parameters', 'Caption'),
    ...grid('parameters', ['Name', 'Type', 'Required', 'Description'], ['21%', '18%', '14%', '47%'], PARAMETERS, 'parameter_'),
    ...paragraph('request_heading', 'Example request', 'Heading3'),
    // It follows a table, so it gets a little more room than the style gives.
    cell('request_heading', { spacingBefore: '14pt' }),
    ...hint('request_example', '[Request line and headers]', 'Code'),
    ...paragraph('response_heading', 'Example response', 'Heading3'),
    ...hint('response_example', '[Status line and body]', 'Code'),
    ...paragraph('errors', 'Error codes', 'Heading1'),
    ...grid('error_table', ['Code', 'Name', 'Meaning and remedy'], ['16%', '27%', '57%'], ERRORS, 'error_'),
    ...paragraph('changelog', 'Changelog', 'Heading1'),
    ...grid('change_table', ['Version', 'Date', 'Change'], ['16%', '18%', '66%'], CHANGES, 'change_'),
    { action: 'bookmark', target: 'change_table', name: 'astra_body_end', at: 'end' },
    { action: 'delete', target: blank },
    { action: 'headerFooter', operation: 'set', targetType: 'header', text: '{title}' },
    { action: 'headerFooter', operation: 'set', targetType: 'footer', text: '\tPage {page} of {pages}' },
  ] as Operation[];
};
