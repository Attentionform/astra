/**
 * Which state of a document with tracked changes an export shows. `final` is the document with every change accepted
 * (no deleted text, no deleted rows left as empty lines); `original` is the document with every change rejected.
 * The open document is not touched: the view is made from a copy.
 */
import type { DocumentAST } from '../ast';
import { DocxParser } from '../parser';
import { OperationEngine } from '../operation-engine';
import { toError } from '../errors';

export type ExportView = 'final' | 'original';

const PENDING = /<w:(?:ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge)\b/;
const PARTS = ['word/document.xml', 'word/footnotes.xml', 'word/endnotes.xml'];

function hasPendingRevisions(parser: DocxParser): boolean {
  const zip = parser.getZipAdapter();
  return PARTS.some((part) => {
    const xml = zip.readTextOrNull(part);
    return xml !== null && PENDING.test(xml);
  });
}

/** The document and parser to export for a view. A document without tracked changes is returned as it is. */
export async function exportView(parser: DocxParser, ast: DocumentAST, view: ExportView = 'final'): Promise<{ parser: DocxParser; ast: DocumentAST }> {
  if (view !== 'final' && view !== 'original') {
    throw toError('E_VALIDATION', `export: unknown view "${String(view)}".`, 'Use view "final" (all changes accepted) or "original" (all changes rejected).');
  }
  if (!hasPendingRevisions(parser)) return { parser, ast };
  // The macro gate was passed when the document was opened; the copy holds what the open document holds.
  const copy = new DocxParser(parser.rezip(), { allowMacros: true });
  const copyAst = await copy.getAST();
  const result = await new OperationEngine(copyAst, copy).executeBatch({
    operations: [{ action: 'trackedChange', operation: view === 'final' ? 'acceptAll' : 'rejectAll' }],
  } as never);
  if (!result.success) {
    throw toError('E_VALIDATION', `export: the ${view} view could not be made (${JSON.stringify(result.errors ?? [])}).`, 'Resolve the tracked changes first, or export the file with its markup as a PDF.');
  }
  return { parser: copy, ast: copyAst };
}
