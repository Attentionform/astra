import type { Operation } from '../../operation-schema';
import { MANUSCRIPT, themed } from '../themes';
import type { Recipe } from './run';

/**
 * The novel, in standard manuscript format: the author's address at the top left of a title page, the title, the byline and the word count below
 * it, and the first chapter on the next page. The pages after the title page carry a running header with the surname, the title and the page
 * number at the right. The manuscript look (12 pt Times New Roman, double spacing, a first-line indent, no space between paragraphs, no rules) is
 * set here, with `namedStyle modify` on the styles of the blank document, so that the recipe printed by `astra template recipe novel` gives the same
 * document on any blank page. A style guide's fonts, colours and sizes replace those of the manuscript.
 */
export const novel: Recipe = ({ blank, look }) => {
  const m = themed(MANUSCRIPT, look);
  const pt = (halfPoints: number): string => `${halfPoints / 2}pt`;
  const modify = (styleName: string, properties: Record<string, unknown>): Operation => ({ action: 'namedStyle', operation: 'modify', styleName, properties }) as Operation;
  const heading = m.fonts.heading;
  const styles: Operation[] = [
    modify('Normal', { fontFamily: m.fonts.body, fontSize: pt(m.sizes.body), color: m.colors.ink }),
    modify('Body Text', { lineSpacing: m.line ?? 480, spacingAfter: 0, indentFirstLine: 720 }),
    modify('Title', { fontFamily: m.titleFont ?? heading, fontSize: pt(m.sizes.title), color: m.colors.namedTitle ?? m.colors.ink, caps: true, letterSpacing: 0, alignment: 'center', spacingBefore: 0, spacingAfter: 240, lineSpacing: 240, contextualSpacing: false }),
    modify('Subtitle', { fontFamily: heading, fontSize: pt(m.sizes.body), color: m.colors.ink, alignment: 'center' }),
    modify('Heading 1', { fontFamily: heading, fontSize: pt(m.sizes.h1), color: m.colors.heading1 ?? m.colors.ink, alignment: 'center', pageBreakBefore: true, spacingBefore: 2880, spacingAfter: 480 }),
    modify('Heading 2', { fontFamily: heading, fontSize: pt(m.sizes.h2), color: m.colors.heading2 ?? m.colors.ink }),
    modify('Heading 3', { fontFamily: heading, fontSize: pt(m.sizes.h3), color: m.colors.heading3 ?? m.colors.ink }),
    modify('Heading 4', { fontFamily: heading, fontSize: pt(m.sizes.h4), color: m.colors.muted }),
    // What a writer reaches for later is plain too: no rule, tint or box, the colour of the text, and the spacing of the text.
    modify('Quote', { borderLeft: { style: 'none' }, color: m.colors.ink, lineSpacing: m.line ?? 480, spacingBefore: 0, spacingAfter: 0, indentLeft: 720, indentRight: 0 }),
    modify('Callout', { borderTop: { style: 'none' }, borderLeft: { style: 'none' }, borderBottom: { style: 'none' }, borderRight: { style: 'none' }, fill: 'none', color: m.colors.ink, lineSpacing: m.line ?? 480, spacingBefore: 0, spacingAfter: 0, indentLeft: 0, indentRight: 0 }),
    modify('Caption', { color: m.colors.ink, fontSize: pt(m.sizes.body) }),
    modify('Code', { fontFamily: m.fonts.mono, fontSize: pt(m.sizes.body), color: m.colors.ink, borderLeft: { style: 'none' }, fill: 'none' }),
    // A list is not a paragraph of the text: its items do not take the first-line indent.
    ...['List Bullet', 'List Bullet 2', 'List Number', 'List Number 2'].map((name) => modify(name, { indentFirstLine: 0 })),
    modify('Placeholder', { color: m.colors.placeholder }),
    modify('Header', { fontSize: pt(m.sizes.small), color: m.colors.muted }),
    // A running header in a manuscript is plain text.
    modify('Header Rule', { borderBottom: { style: 'none' } }),
  ];
  const paragraph = (id: string, text: string, styleName: string, more: Record<string, unknown> = {}): Operation[] => [
    { action: 'insert', type: 'paragraph', anchor: 'end', text, id, ...more } as Operation,
    { action: 'namedStyle', operation: 'apply', styleName, target: id } as Operation,
  ];
  const hint = (id: string, text: string, styleName: string): Operation[] => paragraph(id, text, styleName, { placeholder: { name: id } });
  return [
    ...styles,
    ...hint('author_name', '[Author name]', 'NoSpacing'),
    ...hint('street_address', '[Street address]', 'NoSpacing'),
    ...hint('city', '[City, region, postal code]', 'NoSpacing'),
    ...hint('email_phone', '[Email address · Phone]', 'NoSpacing'),
    ...hint('title', '[Title]', 'DocumentTitle'),
    // The title sits about a third of the way down the page.
    { action: 'style', target: 'title', properties: { spacingBefore: '140pt' } },
    ...paragraph('byline', 'by [Author name]', 'Subtitle'),
    { action: 'style', target: 'byline', match: '[Author name]', placeholder: { name: 'byline_name' } },
    ...hint('word_count', '[Approximate word count]', 'Subtitle'),
    ...paragraph('chapter', 'Chapter One', 'Heading1'),
    { action: 'bookmark', target: 'chapter', name: 'astra_body_start', at: 'start' },
    ...hint('opening_line', '[Chapter title or opening line]', 'BodyText'),
    ...hint('chapter_text', '[Begin the chapter here. A first-line indent marks each new paragraph; there is no extra space between paragraphs.]', 'BodyText'),
    { action: 'bookmark', target: 'chapter_text', name: 'astra_body_end', at: 'end' },
    { action: 'delete', target: blank },
    // Every page after the title page (the first page has a header of its own, with nothing in it): surname, title and page number at the right.
    { action: 'headerFooter', operation: 'set', targetType: 'header', pageType: 'first', text: ' ' },
    { action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Surname / {title} / {page}', alignment: 'right', placeholder: { name: 'surname' }, match: 'Surname' },
  ] as Operation[];
};
