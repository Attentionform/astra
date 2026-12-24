import { visibleText } from './ooxml/paragraph-text';
import type { DocumentAST } from './ast';
import type { DocxParser } from './parser';
import { CorePropertiesManipulator, refreshTitleStyleFields } from './manipulators/core-properties';
import { newDocumentTitle } from './ooxml/new-document-parts';

/** The names of the built-in templates; each one except blank writes its own name into dc:title of a new document. */
const TEMPLATE_NAMES = [
  'blank', 'memo', 'report', 'letter', 'proposal', 'invoice', 'research', 'corporate', 'financial',
  'novel', 'academic', 'newsletter', 'api-spec', 'bar-chart-3d',
] as const;

const PLACEHOLDER_TITLES: ReadonlySet<string> = new Set(TEMPLATE_NAMES.map((name) => newDocumentTitle(name).toLowerCase()));

/** The longest title written from the content (the Word Info panel shows one line). */
export const DERIVED_TITLE_MAX = 200;

/** The tool name: the application a file was made by, and the creator older files may carry. A new file carries no creator. */
const DEFAULT_CREATOR = 'ASTra';

/** True when docProps/app.xml names ASTra as the application: the file was created by ASTra, not imported from elsewhere. */
function createdByAstra(parser: DocxParser | undefined): boolean {
  const app = parser?.getZipAdapter().readTextOrNull('docProps/app.xml');
  if (!app) return false;
  const name = /<(?:[\w.-]+:)?Application\b[^>]*>([^<]*)</.exec(app)?.[1];
  return name !== undefined && name.trim().toLowerCase() === DEFAULT_CREATOR.toLowerCase();
}

/** True for an empty title and for the name of a built-in template ("Report", "Memo"). */
export function isPlaceholderTitle(title: unknown): boolean {
  if (typeof title !== 'string') return true;
  const clean = title.replace(/\s+/g, ' ').trim().toLowerCase();
  return clean === '' || PLACEHOLDER_TITLES.has(clean);
}

function cleanTitle(text: unknown): string {
  const plain = typeof text === 'string' ? Array.from(text, (ch) => (ch.charCodeAt(0) < 32 || ch.charCodeAt(0) === 127 ? ' ' : ch)).join('').replace(/\s+/g, ' ').trim() : '';
  return plain.length > DERIVED_TITLE_MAX ? plain.slice(0, DERIVED_TITLE_MAX).trimEnd() : plain;
}

export interface DerivedTitle {
  title: string;
  /** Where it came from: the cover page, the title place of a template, a paragraph in the Title style, or the first Heading 1. */
  from: 'cover page' | 'title place' | 'Title' | 'Heading 1';
  /** Set when the document has a place for its title that is still to be filled. */
  titleWaiting?: boolean;
}

/**
 * The title the content proposes: the cover page title, else the title place of a template (the subject of a memo or a letter),
 * else the first paragraph in the Title style, else the first Heading 1. Text that is itself a template placeholder is no candidate.
 */
export function deriveTitleFromContent(ast: DocumentAST): DerivedTitle | null {
  const nodes = ast.sections.flatMap((section) => section.nodes);
  /** A paragraph that can give the title: a block paragraph, or one in a table (a cover band is a table). */
  interface Candidate { id: string; xml: Element; fallbackText: string; fallbackStyle?: string }
  const candidates: Candidate[] = [];
  for (const node of nodes) {
    if (node.type === 'paragraph') candidates.push({ id: node.id, xml: node.xml, fallbackText: node.metadata?.text ?? '', fallbackStyle: node.metadata?.namedStyle ?? undefined });
    else if (node.type === 'table') for (const p of Array.from(node.xml.getElementsByTagName('w:p'))) candidates.push({ id: '', xml: p, fallbackText: '' });
  }
  // The style and the text are read from the paragraph itself: the node's cached metadata is not
  // refreshed by every operation (a style applied by namedStyle leaves it stale).
  const styleOf = (c: Candidate): string | undefined => {
    const pPr = Array.from(c.xml.childNodes as unknown as ArrayLike<Element>).find((n) => n.nodeType === 1 && n.tagName === 'w:pPr');
    const pStyle = pPr ? Array.from(pPr.childNodes as unknown as ArrayLike<Element>).find((n) => n.nodeType === 1 && n.tagName === 'w:pStyle') : undefined;
    return pStyle?.getAttribute('w:val') ?? c.fallbackStyle;
  };
  const textOf = (c: Candidate): string => {
    const text = visibleText(c.xml);
    return text !== '' ? text : c.fallbackText;
  };
  const pick = (match: (c: Candidate) => boolean, from: DerivedTitle['from']): DerivedTitle | null => {
    for (const c of candidates) {
      if (!match(c)) continue;
      const title = cleanTitle(textOf(c));
      // A template's own prompt in square brackets ("[Report title]") is not a title either.
      if (title !== '' && !isPlaceholderTitle(title) && !/^\[[^\]]*\]$/.test(title)) return { title, from };
    }
    return null;
  };
  const cover = (c: Candidate) => c.id.startsWith('cover_title_');
  const titlePlace = (c: Candidate) => Array.from(c.xml.getElementsByTagName('w:bookmarkStart')).some((b) => b.getAttribute('w:name') === 'astra_slot_title');
  const titleStyle = (c: Candidate) => styleOf(c) === 'Title' || styleOf(c) === TITLE_STYLE_ID;
  return (
    pick(cover, 'cover page') ??
    pick(titlePlace, 'title place') ??
    pick(titleStyle, 'Title') ??
    // Said with `titleWaiting`, so that a caller can propose a heading without writing it down while the title's place is still empty.
    (() => {
      const heading = pick((c) => styleOf(c) === 'Heading1', 'Heading 1');
      const waiting = candidates.some((c) => (cover(c) || titlePlace(c) || titleStyle(c) || c.xml.getElementsByTagName('w:sdt').length > 0) && /\[[^\]]*title\]/i.test(textOf(c)));
      return heading && waiting ? { ...heading, titleWaiting: true } : heading;
    })()
  );
}

/** The paragraph style of the title in the built-in templates. */
const TITLE_STYLE_ID = 'DocumentTitle';

/** The words of the first paragraph in the Document Title style, or an empty string: what a `STYLEREF "Document Title"` field shows. */
export function titleParagraphText(dom: Document): string {
  for (const paragraph of Array.from(dom.getElementsByTagName('w:p'))) {
    if (paragraph.getElementsByTagName('w:pStyle')[0]?.getAttribute('w:val') !== TITLE_STYLE_ID) continue;
    const text = cleanTitle(visibleText(paragraph as unknown as Element));
    if (text !== '') return text;
  }
  return '';
}

/**
 * Brings the words that a `STYLEREF "Document Title"` field shows up to date with that paragraph. Word and LibreOffice compute the field themselves;
 * this keeps the stored words true for everything that reads them. Only a file ASTra made is touched.
 */
export function syncTitleStyleFields(parser: DocxParser | undefined): void {
  if (!parser || !createdByAstra(parser)) return;
  // Most documents have no such field: their text is not searched after every operation.
  const zip = parser.getZipAdapter();
  if (!zip.entryNames?.().some((name) => /^word\/(header|footer)\d*\.xml$/.test(name) && zip.readText(name).includes('STYLEREF'))) return;
  const heading = titleParagraphText(parser.getDocumentDom() as unknown as Document);
  if (heading) refreshTitleStyleFields(parser.getZipAdapter(), heading);
}

export interface DocumentIdentityResult {
  /** Set when dc:title was a placeholder and is now written from the content. */
  titleSetFrom?: DerivedTitle['from'];
  title?: string;
  /** Set when the creator was the tool default and a configured author replaced it. */
  creatorSet?: string;
}

/** The parts that `applyDocumentIdentity` may write. All are small. */
const IDENTITY_PARTS = /^(docProps\/core\.xml|\[Content_Types\]\.xml|_rels\/\.rels|word\/(header|footer)\d*\.xml)$/;

/**
 * Keeps what `applyDocumentIdentity` may change, and returns a function that puts it back. A save that is refused must leave the open
 * document as it was.
 */
export function holdDocumentIdentity(ast: DocumentAST, parser: DocxParser): () => void {
  const zip = parser.getZipAdapter();
  const names = () => (zip.entryNames?.() ?? []).filter((name) => IDENTITY_PARTS.test(name));
  const held = new Map(names().map((name) => [name, Buffer.from(zip.readBuffer!(name)!)]));
  const metadata = ast.metadata ? { ...ast.metadata } : ast.metadata;
  return () => {
    for (const name of names()) if (!held.has(name)) zip.removeFile!(name);
    for (const [name, bytes] of held) if (!zip.readBuffer!(name)?.equals(bytes)) zip.writeBuffer!(name, bytes);
    ast.metadata = metadata;
  };
}

/**
 * A document ASTra made should not be saved with a placeholder title (none, or the template's own name), and a document made under a
 * configured author (--author, ASTRA_AUTHOR, or the session's author) should name that author. Both changes are
 * made only when the current value is the tool's own default: a title or creator that the caller or
 * the file already had is never touched. A file from another application keeps its title, also an empty one, because a TITLE field
 * in its header would show a title written here. Returns what it changed so the caller can report it.
 */
export function applyDocumentIdentity(ast: DocumentAST, parser: DocxParser | undefined): DocumentIdentityResult {
  const result: DocumentIdentityResult = {};
  const patch: { title?: string; creator?: string; lastModifiedBy?: string } = {};

  // The name of a template ("Report", "Memo") is a placeholder only in a file ASTra made from that template; in a file
  // from another application it is a title somebody chose.
  if (isPlaceholderTitle(ast.metadata?.title) && createdByAstra(parser)) {
    const derived = deriveTitleFromContent(ast);
    // A heading ("Executive summary") is not written over a title that is still to be filled: once written it would stay.
    if (derived && !derived.titleWaiting) {
      patch.title = derived.title;
      result.title = derived.title;
      result.titleSetFrom = derived.from;
    }
  }

  syncTitleStyleFields(parser);

  const author = typeof ast.settings?.defaultAuthor === 'string' ? ast.settings.defaultAuthor.trim() : '';
  const creator = typeof ast.metadata?.creator === 'string' ? ast.metadata.creator.trim() : '';
  // A file ASTra made carries no creator (or the tool name): a configured author fills it. A creator somebody set is kept.
  const creatorIsToolDefault = creator === DEFAULT_CREATOR || (creator === '' && createdByAstra(parser));
  if (author !== '' && author !== DEFAULT_CREATOR && creatorIsToolDefault) {
    patch.creator = author;
    patch.lastModifiedBy = author;
    result.creatorSet = author;
  }

  if (Object.keys(patch).length === 0) return result;
  new CorePropertiesManipulator(ast, parser?.getZipAdapter()).update(patch);
  return result;
}
