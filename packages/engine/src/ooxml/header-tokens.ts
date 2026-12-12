/**
 * The tokens of header and footer text, as live fields: `{title}`, `{page}`, `{pages}` and `{date}`. Every other text is written as it is.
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

const fieldOf = (token: HeaderToken, values: TokenValues): string => {
  if (token === 'title') return fieldXml('TITLE', values.title);
  if (token === 'page') return fieldXml('PAGE', '1');
  if (token === 'pages') return fieldXml(`PAGEREF ${END_BOOKMARK} \\* ARABIC`, '1');
  return fieldXml('CREATEDATE \\@ "d MMMM yyyy"', `${values.date.getUTCDate()} ${MONTHS[values.date.getUTCMonth()]} ${values.date.getUTCFullYear()}`);
};

/** The runs of one piece of header or footer text. */
export function tokenRuns(text: string, values: TokenValues): string {
  return text
    .split(/(\{[^{}]*\})/)
    .filter((part) => part !== '')
    .map((part) => {
      const word = /^\{([^{}]*)\}$/.exec(part)?.[1].toLowerCase();
      return (HEADER_TOKENS as readonly string[]).includes(word ?? '') ? fieldOf(word as HeaderToken, values) : textRun(part);
    })
    .join('');
}
