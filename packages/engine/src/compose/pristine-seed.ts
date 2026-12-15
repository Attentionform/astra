import type { DocxParser } from '../parser';
import type { DocumentAST } from '../ast';

// The blank-document check lives in its own module so the cover page operation can use it without importing the whole
// compose pipeline (which imports the operation engine, which imports it). Designed templates are recognised by their
// marker and manifest instead (template-seed.ts).

const LONE_EMPTY_PARAGRAPH = /^<w:p(\s[^>]*)?>\s*(<w:pPr>\s*(<w:pStyle w:val="Normal"\s*\/>)?\s*<\/w:pPr>)?\s*<\/w:p>$|^<w:p(\s[^>]*)?\/>$/;

/**
 * The id of the only body node when the open document is one empty paragraph, otherwise null.
 *
 * That is what a blank document is. It holds nothing to lose, so compose and a cover page may replace it, also after the file
 * was saved and opened again. The paragraph must be exactly empty: no run, no section break, bookmark, field or drawing, and no
 * paragraph properties beyond the Normal style. The document must also hold no tracked change, header, footer, chart, media
 * file, footnote, endnote or comment.
 */
export function loneEmptyParagraphIds(parser: DocxParser): string[] | null {
  let summary: {
    hasTrackedChanges?: boolean;
    headers?: unknown[];
    footers?: unknown[];
    charts?: unknown[];
    mediaFiles?: Record<string, unknown>;
    nodes?: Array<{ id?: string; type?: string; text?: string; rawXml?: string; hasTrackedChanges?: boolean }>;
  };
  try {
    summary = parser.getStructuralSummary() as typeof summary;
  } catch {
    return null;
  }
  const nodes = summary.nodes ?? [];
  if (nodes.length !== 1) return null;
  if (summary.hasTrackedChanges === true) return null;
  if (Object.keys(summary.mediaFiles ?? {}).length > 0) return null;
  if ((summary.headers ?? []).length > 0) return null;
  if ((summary.footers ?? []).length > 0) return null;
  if ((summary.charts ?? []).length > 0) return null;

  try {
    const zip = parser.getZipAdapter();
    for (const part of ['word/footnotes.xml', 'word/endnotes.xml', 'word/comments.xml', 'word/commentsExtended.xml']) {
      if (zip.hasFile(part)) return null;
    }
  } catch {
    return null;
  }

  const node = nodes[0];
  if (!node.id || node.type !== 'paragraph' || node.hasTrackedChanges === true) return null;
  if ((node.text ?? '').trim() !== '') return null;
  if (!LONE_EMPTY_PARAGRAPH.test((node.rawXml ?? '').replace(/\sxmlns(:\w+)?="[^"]*"/g, '').trim())) return null;
  return [node.id];
}

/**
 * The id of the empty paragraph that a new blank document still holds after `coverPage` put its cover in front, otherwise null. The cover is a section of its
 * own, so the body section holds nothing but that paragraph, which is the seed that compose replaces in a document without a cover. The paragraph must
 * be exactly empty, as in `loneEmptyParagraphIds`: a bookmark, a field or a property of its own means that somebody used it, and it stays.
 */
export function emptyParagraphAfterCover(ast: DocumentAST): string[] | null {
  if (ast.sections.length < 2) return null;
  const nodes = ast.sections[ast.sections.length - 1].nodes;
  if (nodes.length !== 1 || nodes[0].type !== 'paragraph') return null;
  const paragraph = nodes[0].xml as Element;
  const parts = Array.from(paragraph.childNodes).filter((n) => n.nodeType === 1) as Element[];
  const plain = parts.every((el) => {
    if (el.tagName !== 'w:pPr') return false;
    const props = Array.from(el.childNodes).filter((n) => n.nodeType === 1) as Element[];
    return props.every((prop) => prop.tagName === 'w:pStyle' && prop.getAttribute('w:val') === 'Normal');
  });
  return plain && (paragraph.textContent ?? '').trim() === '' ? [nodes[0].id] : null;
}
