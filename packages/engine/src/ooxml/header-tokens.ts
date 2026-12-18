/**
 * The tokens of header and footer text, as live fields: `{title}`, `{page}`, `{pages}` and `{date}`. Every other text is written as it is.
 * `{title}` is the document title; a document that has none yet but has a paragraph in the Document Title style (a new one from a template) gets a
 * field that shows that paragraph.
 * `{pages}` is a `PAGEREF` to the end bookmark, which Word and LibreOffice both compute and which follows the numbering as it runs (see
 * end-bookmark.ts), and `{date}` is the date the document was made, which does not change each time the document is opened.
 */
import { END_BOOKMARK } from './end-bookmark';
import { runContentXml } from './paragraph-text';

export const HEADER_TOKENS = ['title', 'page', 'pages', 'date'] as const;
type HeaderToken = (typeof HEADER_TOKENS)[number];

/** What a field shows until the program that opens the document computes it. */
export interface TokenValues {
  title: string;
  /** The title comes from a paragraph in the Title style, not from the document's properties: the field follows that paragraph. */
  titleFromStyle?: boolean;
  date: Date;
}

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

const escapeXml = (text: string): string => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const textRun = (text: string): string => `<w:r>${runContentXml(escapeXml(text), true)}</w:r>`;

const fieldXml = (instr: string, cached: string): string =>
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  `<w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>` +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  textRun(cached) +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>';

const fieldOf = (token: HeaderToken, values: TokenValues, numbers: string | undefined): string => {
  if (token === 'title') return fieldXml(values.titleFromStyle ? 'STYLEREF "Document Title"' : 'TITLE', values.title);
  if (token === 'page') return fieldXml(numbers ? `PAGE \\* ${numbers}` : 'PAGE', '1');
  if (token === 'pages') return fieldXml(`PAGEREF ${END_BOOKMARK} \\* ${numbers ?? 'ARABIC'}`, '1');
  return fieldXml('CREATEDATE \\@ "d MMMM yyyy"', `${values.date.getUTCDate()} ${MONTHS[values.date.getUTCMonth()]} ${values.date.getUTCFullYear()}`);
};

/** The runs of one piece of header or footer text. `numbers` is the format switch of the page fields, such as `roman`. */
export function tokenRuns(text: string, values: TokenValues, numbers?: string): string {
  return text
    .split(/(\{[^{}]*\})/)
    .filter((part) => part !== '')
    .map((part) => {
      const word = /^\{([^{}]*)\}$/.exec(part)?.[1].toLowerCase();
      return (HEADER_TOKENS as readonly string[]).includes(word ?? '') ? fieldOf(word as HeaderToken, values, numbers) : textRun(part);
    })
    .join('');
}

/** The width of the text of a section, in twips. */
export function sectionTextWidth(sectPr: Element | undefined): number {
  const attr = (tag: string, name: string): number => Number(sectPr?.getElementsByTagName(tag)[0]?.getAttribute(name) ?? 0);
  return Math.max(720, (attr('w:pgSz', 'w:w') || 12240) - attr('w:pgMar', 'w:left') - attr('w:pgMar', 'w:right') - attr('w:pgMar', 'w:gutter'));
}

/** The text of a header or footer by position. */
export interface PositionedText {
  left?: string;
  center?: string;
  right?: string;
}

export interface HeaderParagraphLayout {
  /** `Header` or `Footer`, when the document has that style; `tabsOfStyle` are the tab positions it sets. */
  styleId?: string;
  tabsOfStyle?: readonly number[];
  width: number;
  values: TokenValues;
  /** Alignment of a paragraph without centre or right text. */
  align?: string;
  numbers?: string;
  /** Write single spacing with no gap after on the paragraph, when no style gives it spacing. */
  singleSpaced?: boolean;
}

/** The one paragraph of a header or footer: left text, then a tab to the centre and one to the right edge, as far as they are used. */
export function headerParagraph(text: PositionedText, layout: HeaderParagraphLayout): string {
  const own: Array<[string, number]> = [];
  if (text.center) own.push(['center', Math.round(layout.width / 2)]);
  if (text.right) own.push(['right', layout.width]);
  const clear = own.length === 0 ? [] : (layout.tabsOfStyle ?? []).filter((pos) => !own.some(([, at]) => at === pos));
  const tabs = [...clear.map((pos): [string, number] => ['clear', pos]), ...own].sort((a, b) => a[1] - b[1]);
  const pPr =
    (layout.styleId ? `<w:pStyle w:val="${layout.styleId}"/>` : '') +
    (tabs.length === 0 ? '' : `<w:tabs>${tabs.map(([val, pos]) => `<w:tab w:val="${val}" w:pos="${pos}"/>`).join('')}</w:tabs>`) +
    (layout.singleSpaced ? '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>' : '') +
    (layout.align && own.length === 0 ? `<w:jc w:val="${layout.align}"/>` : '');
  const tab = '<w:r><w:tab/></w:r>';
  const runs = (part: string): string => tokenRuns(part, layout.values, layout.numbers);
  const body = runs(text.left ?? '') + (text.center ? tab + runs(text.center) : '') + (text.right ? tab + runs(text.right) : '');
  return `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${body}</w:p>`;
}
