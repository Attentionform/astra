/**
 * Anchors that point at a paragraph an earlier operation removed on purpose.
 *
 * A cover page on a fresh template removes the placeholder paragraph that the caller saw in `inspect`. An operation that
 * still names that paragraph as its anchor is not an error: it means "where that paragraph was", which is the start of the
 * content after the cover. The removal records where the paragraph's place went, and the next operation that anchors to it
 * is moved there and says so.
 */
import type { DocumentAST } from '../ast';
import { findNode } from './base';

/** Where the place of a removed node went: before this node, or (when nothing follows) the end of the document. */
type Place = { before: string } | { end: true };

const removed = new WeakMap<DocumentAST, Map<string, Place>>();

/** Records that these nodes were removed and that anchors to them mean `place`. */
export function recordRemovedNodes(ast: DocumentAST, ids: readonly string[], firstNodeAfter: string | undefined): void {
  let map = removed.get(ast);
  if (!map) removed.set(ast, (map = new Map()));
  for (const id of ids) map.set(id, firstNodeAfter ? { before: firstNodeAfter } : { end: true });
}

/**
 * Moves the anchor of an operation that names a removed node to where that node was. Returns a note for the caller, or
 * undefined when the operation was not changed. A node that exists, or an anchor that was never recorded, is left alone.
 */
export function redirectRemovedAnchor(ast: DocumentAST, op: unknown): string | undefined {
  const map = removed.get(ast);
  if (!map || map.size === 0) return undefined;
  const fields = op as Record<string, unknown>;
  const holders: Record<string, unknown>[] = [fields];
  if (typeof fields['params'] === 'object' && fields['params'] !== null) holders.push(fields['params'] as Record<string, unknown>);
  for (const holder of holders) {
    const anchor = holder['anchor'];
    if (typeof anchor !== 'string' || !map.has(anchor) || findNode(ast, anchor)) continue;
    const place = map.get(anchor)!;
    if ('before' in place && findNode(ast, place.before)) {
      holder['anchor'] = place.before;
      holder['position'] = 'before';
      return `The anchor ${anchor} was removed by an earlier operation (the placeholder paragraph under the cover page): the new content went where it was, before ${place.before}.`;
    }
    holder['anchor'] = 'end';
    holder['position'] = 'after';
    return `The anchor ${anchor} was removed by an earlier operation (the placeholder paragraph under the cover page) and nothing follows the cover: the new content went to the end of the document.`;
  }
  return undefined;
}
