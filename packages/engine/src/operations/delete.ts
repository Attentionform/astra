import { DocumentAST, Node } from '../ast';
import { trackDeletedBlock } from '../ooxml/tracked-marks';
import { removeFromToc } from '../ooxml/toc-wrapper';
import { takeRevisionId } from '../ooxml/revision-ids';
import { resolveRevisionStamp } from '../ooxml/track-changes-emitter';
import { BaseOperation, validateVersion } from './base';
import { DocxParser } from '../parser';
import { executeTrackedChange } from './trackedChange';
import { trackingRequested } from '../tracking-policy';

/**
 * Remove one or more nodes (`action: 'delete'`). With `trackChanges` the deletion is a tracked change by `author` on `date`. A target that is not in the document is skipped, and `strict` makes it an error.
 */
export interface DeleteOperation extends BaseOperation {
  action: 'delete';
  target: string | string[];
  trackChanges?: boolean;
  /** Explicit author for tracked revisions (flat alias). */
  author?: string;
  /** Explicit date (ISO 8601) for tracked revisions; defaults to the current time. */
  date?: string;
  /** When true, a missing target throws instead of landing in `skipped`. */
  strict?: boolean;
  /** What to do with references to what is deleted; without it such a delete is refused. */
  references?: 'convert-to-text' | 'remove';
  params?: Record<string, unknown>;
}

/**
 * What a delete operation reports. `deleted` are the ids that were removed and `skipped` are the ids that were not in the document. A missing id is skipped and is not an error, unless `strict` is set, which makes it throw and rolls the batch back.
 * `revisionIds` are the tracked changes that it made.
 */
export interface DeleteResult {
  deleted: string[];
  skipped: string[];
  revisionIds?: number[];
}

export function executeDelete(op: DeleteOperation, ast: DocumentAST, parser?: DocxParser): DeleteResult {
  const raw = (op.params || {}) as Record<string, unknown>;
  const pick = <T>(key: string, flat: T | undefined): T | undefined =>
    raw[key] !== undefined ? (raw[key] as T) : flat;
  const resolvedTarget = (pick('target', op.target) ?? op.target) as string | string[];
  const targets = Array.isArray(resolvedTarget) ? resolvedTarget : [resolvedTarget];
  if (targets.length === 0 || !targets[0]) throw new Error("Delete operation requires a target");

  const deleted: string[] = [];
  const skipped: string[] = [];
  const revisionIds: number[] = [];
  const seenTarget = new Set<string>();

  // Tracking: an explicit per-op trackChanges (flat or in params) wins; otherwise the document setting decides
  // (src/tracking-policy.ts). A tracked paragraph delete keeps the node: its text becomes w:del and its paragraph mark
  // a deleted mark, and the id is reported in `deleted` as the recorded deletion. A table or other structural node has
  // no paragraph-level form (whole-node removal is a table-row change, M5), so it fails closed instead of silently
  // vanishing.
  const trackedDelete = trackingRequested(op, ast.settings.trackChanges);

  const findNode = (target: string): { sectionIdx: number; index: number; node: Node } | null => {
    for (let si = 0; si < ast.sections.length; si++) {
      const index = ast.sections[si].nodes.findIndex(n => n.id === target);
      if (index !== -1) return { sectionIdx: si, index, node: ast.sections[si].nodes[index] };
    }
    return null;
  };

  if (trackedDelete) {
    // Fail-closed pre-scan: classify every deduplicated target BEFORE any
    // mutation so a structural target aborts the whole op with nothing
    // applied. Missing targets keep legacy warn/skip/strict behavior.
    for (const target of targets) {
      if (seenTarget.has(target)) continue;
      const found = findNode(target);
      if (!found) continue;
      validateVersion(found.node, op.expectedVersion);
      const tag = (found.node.xml as Element)?.tagName;
      if (tag !== 'w:p' && tag !== 'w:tbl') {
        throw Object.assign(
          new Error(
            `E_VALIDATION: delete of ${found.node.type} node '${target}' under trackChanges:true is not supported: ` +
            `whole-node removal requires structural revision markers (w:cellDel and related track-change records) ` +
            `which the engine does not emit; applying it would silently drop the revision. ` +
            `Remedy: re-run with trackChanges:false to delete outright, ` +
            `or delete contained paragraphs individually for paragraph-level (w:del) revisions.`
          ),
          {
            code: 'E_VALIDATION' as const,
            retryable: false as const,
            remedy: "Re-run with trackChanges:false to delete outright, or delete contained paragraphs individually for paragraph-level (w:del) revisions.",
          }
        );
      }
    }
    seenTarget.clear();
  }

  for (const target of targets) {
    // D2 skippedIds dedupe: same ghost twice in one op reports once.
    if (seenTarget.has(target)) continue;
    seenTarget.add(target);
    let found = false;
    for (const section of ast.sections) {
      const index = section.nodes.findIndex(n => n.id === target);
      if (index !== -1) {
        const node = section.nodes[index];
        validateVersion(node, op.expectedVersion);

        if (trackedDelete && (node.xml as Element).tagName === 'w:tbl') {
          // Word marks every row of a deleted table as a deleted row with its content deleted. A table this author inserted
          // and now deletes was never anyone else's: it goes without a trace.
          const stamp = resolveRevisionStamp(op.author ?? raw.author as string | undefined, op.date ?? raw.date as string | undefined, ast.settings.defaultAuthor);
          const tbl = node.xml as Element;
          const rowsOf = Array.from(tbl.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).localName === 'tr');
          const markOf = (row: Element, name: string): Element | undefined => {
            const trPr = Array.from(row.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === 'trPr');
            return trPr && Array.from(trPr.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === name);
          };
          if (rowsOf.some((row) => markOf(row, 'del'))) {
            throw new Error(`E_VALIDATION: table '${target}' already has rows deleted by a tracked change. Remedy: accept or reject that change first.`);
          }
          if (rowsOf.length && rowsOf.every((row) => markOf(row, 'ins')?.getAttribute('w:author') === stamp.author)) {
            node.xml.parentNode?.removeChild(node.xml);
            section.nodes.splice(index, 1);
          } else {
            revisionIds.push(...trackDeletedBlock(tbl, { author: stamp.author, date: stamp.date, next: () => takeRevisionId(ast) }));
            node.metadata.hasTrackedChanges = true;
            node.version += 1;
          }
        } else if (trackedDelete) {
          const out = executeTrackedChange({
            action:'trackedChange', operation:'delete', target,
            author: op.author ?? raw.author as string | undefined,
            date: op.date ?? raw.date as string | undefined,
            expectedVersion: op.expectedVersion,
          }, ast, parser!);
          if (out && 'revisionIds' in out) revisionIds.push(...out.revisionIds);
          // Node stays addressable: do NOT remove from DOM, AST, or nodeMap.
        } else {
          // Remove from DOM; a table of contents that loses its last paragraph goes with it.
          removeFromToc(node.xml as Element);

          // Remove from AST
          section.nodes.splice(index, 1);
        }

        found = true;
        deleted.push(target);
        break;
      }
    }
    // Keep parser.nodeMap consistent so stale lookups fail instead of
    // returning detached XML elements. Tracked deletes retain the node, so
    // the map entry stays valid and must NOT be removed.
    if (!trackedDelete) {
      parser?.removeFromNodeMap(target);
    }
    if (!found) {
      skipped.push(target);
      if (op.strict === true) {
        throw new Error(`Node ${target} not found for deletion`);
      }
    }
  }
  return { deleted, skipped, ...(revisionIds.length ? {revisionIds} : {}) };
}
