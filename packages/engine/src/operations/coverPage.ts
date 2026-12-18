import { DOMParser } from '../ooxml/dom-parser';
import { DocumentAST } from '../ast';
import { BaseOperation } from './base';
import { DocxParser } from '../parser';
import { toError } from '../errors';
import type { Operation } from '../operation-schema';
import type { StyleGuideConfig } from '../style-guide/types';
import { templateLookOf } from '../style-guide/template-look';
import { SLOT_BOOKMARK_PREFIX } from './placeholder';
import { DESIGN, themed } from '../templates/themes';
import { stylesXml, type Theme } from '../templates/design';
import type { PageSetup } from '../templates/lib';
import { COVER_DESIGNS, COVER_PLACES, COVER_SLOTS, proposalCover, reportCover, type CoverDesign } from '../templates/recipes/covers';
import { logoOperations } from '../templates/recipes/run';
import { HeaderFooterManipulator } from '../manipulators/header-footer';
import { sectionPartHasContent } from './pageSetup';

/**
 * Add a cover page before the first paragraph (`action: 'coverPage'`). `template` picks the design: the cover of the `report` template (a full-width band
 * with the logo, the title and the subtitle) or of the `proposal` template (white at the left, the accent colour at the right). The cover is drawn with
 * the same operations as the template's own cover, in a section of its own that reaches the edge of the paper; the rest of the document keeps its page
 * setup. A value that is left out stays a place that `fill` takes.
 */
export interface CoverPageOperation extends BaseOperation {
  action: 'coverPage';
  template?: CoverDesign;
  title: string;
  subtitle?: string;
  client?: string;
  author?: string;
  date?: string;
  params?: Record<string, unknown>;
}

const num = (el: Element | undefined, name: string, fallback: number): number => {
  const raw = el?.getAttribute(name);
  const value = raw === null || raw === undefined ? NaN : Number(raw);
  return Number.isFinite(value) ? value : fallback;
};

/** The page of the first section: its paper and margins, which the cover is drawn to fit and which the section after it keeps. */
function pageOfFirstSection(parser: DocxParser): PageSetup {
  const sectPr = parser.getSectPrElements()[0];
  const size = sectPr?.getElementsByTagName('w:pgSz')[0];
  const margin = sectPr?.getElementsByTagName('w:pgMar')[0];
  return {
    width: num(size, 'w:w', 12240),
    height: num(size, 'w:h', 15840),
    top: num(margin, 'w:top', 1440),
    bottom: num(margin, 'w:bottom', 1440),
    left: num(margin, 'w:left', 1440),
    right: num(margin, 'w:right', 1440),
    header: num(margin, 'w:header', 720),
    footer: num(margin, 'w:footer', 720),
    gutter: num(margin, 'w:gutter', 0),
  };
}

/** The names of the places of the document, filled or not (a place keeps its name when it is filled): in the body, the headers and footers, and the notes. */
function namedPlaces(parser: DocxParser): Set<string> {
  const zip = parser.getZipAdapter();
  const trees = [parser.getDocumentDom(), ...(zip.entryNames?.() ?? [])
    .filter((entry) => /^word\/(header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(entry))
    .map((entry) => new DOMParser().parseFromString(zip.readText(entry), 'text/xml'))];
  const names = new Set<string>();
  for (const tree of trees) {
    for (const start of Array.from(tree?.getElementsByTagName('w:bookmarkStart') ?? [])) {
      const mark = (start.getAttribute('w:name') ?? '').toLowerCase();
      // One name can stand for several places: `logo__2` is the second.
      if (mark.startsWith(SLOT_BOOKMARK_PREFIX)) names.add(mark.slice(SLOT_BOOKMARK_PREFIX.length).replace(/__\d+$/, ''));
    }
  }
  return names;
}

/** The styles a cover uses are added to a document that has none of them (a file from another program), as the design defines them; one that is there is kept. */
function ensureCoverStyles(styles: Document, theme: Theme, textWidth: number): void {
  const design = new DOMParser().parseFromString(stylesXml(theme, textWidth), 'text/xml');
  const designed = new Map(Array.from(design.getElementsByTagName('w:style')).map((el) => [el.getAttribute('w:styleId') ?? '', el] as const));
  const have = new Set(Array.from(styles.getElementsByTagName('w:style')).map((el) => el.getAttribute('w:styleId') ?? ''));
  const add = (id: string): void => {
    const el = designed.get(id);
    if (have.has(id) || !el) return;
    have.add(id);
    for (const link of ['w:basedOn', 'w:next', 'w:link']) {
      const target = el.getElementsByTagName(link)[0]?.getAttribute('w:val');
      if (target) add(target);
    }
    styles.documentElement.appendChild(styles.importNode(el, true));
  };
  for (const id of ['Title', 'DocumentTitle', 'Subtitle', 'CoverLabel', 'CoverValue']) add(id);
}

/**
 * The operations that draw the cover, which the engine runs one after the other (the batch is all or nothing as a whole): the cover of the design, in a
 * section that has no margins, then the values given, then the guide's logo. A document that has a cover already, or one of the places of the cover, is
 * refused: a name stands for one place.
 */
export function coverPageOperations(op: CoverPageOperation, ast: DocumentAST, parser: DocxParser | undefined, guide?: StyleGuideConfig): Operation[] {
  if (!parser) throw toError('E_VALIDATION', 'a cover page needs the whole document', 'open the document from a file or a buffer.');
  // The fields may be nested in params, as in the other operations; the nested value wins.
  const raw = (op.params ?? {}) as Record<string, unknown>;
  const pick = (key: 'template' | 'title' | 'subtitle' | 'client' | 'author' | 'date'): string | undefined => {
    const value = raw[key] !== undefined ? raw[key] : (op as unknown as Record<string, unknown>)[key];
    if (value === undefined) return undefined;
    if (typeof value !== 'string') throw toError('E_VALIDATION', `coverPage ${key} is text`, `pass ${key} as a string.`);
    return value;
  };
  const design = (pick('template') ?? 'report') as CoverDesign;
  if (!(COVER_DESIGNS as readonly string[]).includes(design)) {
    throw toError('E_VALIDATION', `"${design}" is not a cover design`, `use template: ${COVER_DESIGNS.map((name) => `"${name}"`).join(' or ')}: the cover of that template.`);
  }
  const title = pick('title');
  if (title === undefined || title.trim() === '') throw toError('E_VALIDATION', 'a cover page needs a title', 'pass title: the text of the cover title.');
  const styles = parser.getStylesDom();
  if (!styles) throw toError('E_VALIDATION', 'this document has no style sheet to draw a cover with', 'open a Word document, or create one with new_document.');
  const first = ast.sections[0]?.nodes[0];
  if (!first) throw toError('E_VALIDATION', 'a cover page cannot go into an empty document', 'the document has no paragraph to put it before.');

  const taken = namedPlaces(parser);
  const clash = COVER_SLOTS[design].filter((slot) => taken.has(slot));
  if (clash.length > 0) {
    throw toError(
      'E_VALIDATION',
      `the document already has ${clash.length === 1 ? 'a place' : 'places'} called ${clash.map((name) => `"${name}"`).join(', ')}, which the ${design} cover makes too`,
      'a document made from a template that has a cover (report, proposal) already has one: fill its places with the fill operation instead.',
    );
  }

  const { look } = templateLookOf(guide);
  const theme = themed(DESIGN, look);
  const page = pageOfFirstSection(parser);
  ensureCoverStyles(styles, theme, page.width - page.left - page.right - (page.gutter ?? 0));

  const context = { page, theme, ...(look ? { look } : {}), blank: first.id };
  const cover = (design === 'report' ? reportCover : proposalCover)(context, { existing: true });
  // The cover has no header or footer of its own. A section without a header takes the one of the section before it, and the document's first section
  // is now the cover, so the body would show the cover's empty one: the body gets a copy of the header and footer that the first section has (every
  // page type), and the cover drops them. `bleed` would refuse to replace a header with words in it.
  const manipulator = new HeaderFooterManipulator(ast, parser);
  const moved: Operation[] = [];
  const dropped: Operation[] = [];
  for (const targetType of ['header', 'footer'] as const) {
    for (const pageType of ['default', 'first', 'even'] as const) {
      if (!sectionPartHasContent(manipulator, parser, targetType, 0, pageType)) continue;
      const own = manipulator.findPart({ targetType, pageType, sectionIndex: 0 })!;
      const relsPath = own.partPath.replace(/^word\//, 'word/_rels/') + '.rels';
      if (parser.getZipAdapter().hasFile(relsPath)) {
        throw toError('E_VALIDATION', `the ${pageType} ${targetType} of the first section has a picture or a link, which a cover cannot carry over to the body`, `remove it first ({"action":"headerFooter","operation":"remove","targetType":"${targetType}","pageType":"${pageType}","sectionIndex":1}) or put the cover in by hand.`);
      }
      const xml = parser.getZipAdapter().readText(own.partPath);
      moved.push({ action: 'headerFooter', operation: 'set', targetType, pageType, sectionIndex: 2, xmlContent: xml } as Operation);
      dropped.push({ action: 'headerFooter', operation: 'remove', targetType, pageType, sectionIndex: 1 } as Operation);
    }
  }
  const operations = [...cover.open, ...cover.draw, ...cover.close, ...moved, ...dropped, ...cover.bleed];

  const places = COVER_PLACES[design];
  const values: Record<string, string> = { [places.title]: title };
  for (const field of ['subtitle', 'client', 'author', 'date'] as const) {
    const value = pick(field);
    if (value !== undefined && value !== '') values[places[field]] = value;
  }
  return [...operations, { action: 'fill', values } as Operation, ...logoOperations(operations, look ? { ...look, logoInHeader: false } : look, page)];
}
