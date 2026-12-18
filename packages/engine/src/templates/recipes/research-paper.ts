import type { Operation } from '../../operation-schema';
import type { Recipe } from './run';

const SECTIONS = [
  ['introduction', 'Introduction', 'State the problem, why it matters and what this paper contributes.'],
  ['methods', 'Methods', 'Describe the data, the procedure and how results were checked.'],
  ['results', 'Results', 'Report what was found. Refer to each table and figure by number.'],
  ['discussion', 'Discussion', 'Interpret the results, name the limits and relate them to earlier work.'],
  ['conclusion', 'Conclusion', 'Restate the contribution and what should happen next.'],
] as const;

/** The two-column page: justified 10 pt text with hyphenation, and smaller headings and references. */
const TWO_COLUMN_STYLES: Operation[] = [
  ...([
    ['Normal', { fontSize: '10pt', alignment: 'both' }],
    ['BodyText', { fontSize: '10pt', spacingAfter: '4pt' }],
    ['Heading1', { fontSize: '12pt' }],
    ['Heading2', { fontSize: '11pt' }],
    ['Heading3', { fontSize: '10pt' }],
    ['Reference', { fontSize: '8pt' }],
  ] as const).map(([styleName, properties]) => ({ action: 'namedStyle', operation: 'modify', styleName, properties }) as unknown as Operation),
  { action: 'pageSetup', hyphenation: true } as Operation,
];

/** The research paper: a centred title with the authors, then the abstract between two rules, then numbered sections, references and an appendix. */
const paper = (columns: 1 | 2): Recipe => ({ page, theme, blank }) => {
  const textWidth = page.width - page.left - page.right - (page.gutter ?? 0);
  // A column is narrow already, so the abstract of the two-column page is not set in from it.
  const inset = columns === 1 ? Math.round(textWidth * 0.077) : 0;
  const paragraph = (id: string, text: string, styleName: string, more: Record<string, unknown> = {}): Operation[] => [
    { action: 'insert', type: 'paragraph', anchor: 'end', text, id, ...more } as Operation,
    { action: 'namedStyle', operation: 'apply', styleName, target: id } as Operation,
  ];
  const hint = (id: string, text: string, styleName: string): Operation[] => paragraph(id, text, styleName, { placeholder: { name: id } });
  const style = (target: string, properties: Record<string, unknown>, more: Record<string, unknown> = {}): Operation => ({ action: 'style', target, properties, ...more }) as Operation;
  const rule = { style: 'single', sz: 6, space: 8, color: theme.colors.ink };
  return [
    ...(columns === 2 ? TWO_COLUMN_STYLES : []),
    ...paragraph('title', '[Paper title]', 'DocumentTitle', { placeholder: { name: 'title' } }),
    style('title', { alignment: 'center', spacingAfter: '10pt' }),
    ...paragraph('authors', '[Author names]', 'Normal', { placeholder: { name: 'authors' } }),
    style('authors', { alignment: 'center', fontSize: '12pt', spacingAfter: '2pt' }),
    ...paragraph('affiliations', '[Affiliations and contact]', 'Subtitle', { placeholder: { name: 'affiliations' } }),
    style('affiliations', { alignment: 'center', fontSize: '10pt', spacingAfter: '16pt' }),
    // The title block spans the page; everything after it is in columns.
    ...(columns === 2 ? [{ action: 'insert', type: 'sectionBreak', anchor: 'end', breakType: 'continuous', columns: 2, spacing: 432 } as Operation] : []),
    ...paragraph('abstract_label', 'ABSTRACT', 'CoverLabel'),
    style('abstract_label', { alignment: 'center', indentLeft: inset, indentRight: inset, spacingAfter: '6pt', borderTop: rule }),
    ...hint('abstract', '[Summarise the question, the method, the main result and the conclusion in about 150 to 250 words. The abstract stands alone: a reader decides from it whether to read the paper.]', 'BodyText'),
    style('abstract', { alignment: 'both', indentLeft: inset, indentRight: inset }),
    ...paragraph('keywords', 'Keywords: [keyword, keyword, keyword]', 'BodyText'),
    style('keywords', { indentLeft: inset, indentRight: inset, fontSize: '10pt', spacingAfter: '16pt', borderBottom: rule }),
    style('keywords', { bold: true }, { match: 'Keywords:' }),
    style('keywords', {}, { match: '[keyword, keyword, keyword]', placeholder: { name: 'keywords' } }),

    ...SECTIONS.flatMap(([id, heading, text]): Operation[] => [...paragraph(id, heading, 'Heading1'), ...hint(`${id}_text`, `[${text}]`, 'BodyText')]),
    { action: 'list', operation: 'create', listType: 'outline', target: SECTIONS.map(([id]) => id) },
    { action: 'bookmark', target: 'introduction', name: 'astra_body_start', at: 'start' },
    ...paragraph('references', 'References', 'Heading1'),
    ...hint('references_text', '[Author. Year. Title. Source.]', 'Reference'),
    ...paragraph('appendix', 'Appendix', 'Heading1'),
    ...hint('appendix_text', '[Supplementary material.]', 'BodyText'),
    { action: 'bookmark', target: 'appendix_text', name: 'astra_body_end', at: 'end' },
    { action: 'delete', target: blank },
    { action: 'headerFooter', operation: 'set', targetType: 'footer', text: '\tPage {page} of {pages}' },
  ] as Operation[];
};

export const researchPaper: Recipe = paper(1);
export const researchPaperTwoColumn: Recipe = paper(2);
