import { DocumentAST, Node } from '../ast';
import { BaseOperation, validateVersion, findNode } from './base';
import {
  addComment,
  addCommentReply,
  anchorCommentReply,
  findLastTopLevelCommentId,
  setCommentResolved,
  deleteCommentThread,
} from '../ooxml/comments';
import { createWordElement } from '../ooxml/ns';
import { DocxParser } from '../parser';
import { DOMParser } from '../ooxml/dom-parser';
import { resolveDeterministicAuthor } from '../ooxml/track-changes-emitter';
import { toError } from '../errors';
import { relationshipElements } from '../ooxml/relationships-dom';
import { rowCells, tableRows } from '../ooxml/table-grid';

/** A comment id as a client holds it: the number, or the comment:<n> form that search_content returns. */
const COMMENT_TARGET = /^(?:comment:)?\d+$/;
const COMMENT_TARGET_MESSAGE = 'E_VALIDATION: Supply a comment id such as 3 or comment:3 (the form search_content returns).';
const commentIdOf = (target: string): number => parseInt(target.replace(/^comment:/, ''), 10);

/**
 * Add, reply to, resolve, reopen or delete a comment (`action: 'comment'`). `target` is the node that the comment is on, or the comment that you answer.
 */
export interface CommentOperation extends BaseOperation {
  action: 'comment';
  operation: 'insert' | 'reply' | 'resolve' | 'unresolve' | 'delete';
  target: string; // The paragraph node ID or parent comment ID for replies
  text?: string;
  author?: string;
  date?: string;
}

function firstDirectChild(parent: Element, tag: string): Element | null {
  for (let i = 0; i < parent.childNodes.length; i++) {
    const child = parent.childNodes[i] as Element;
    if (child.nodeType === 1 && child.tagName === tag) return child;
  }
  return null;
}

/**
 * A-3: comment markers (w:commentRangeStart/w:r) are only valid inside a
 * w:p. A table node routes to its first-cell paragraph
 * (w:tr[0]->w:tc[0]->w:p[0], created if absent) instead of emitting
 * w:r-under-w:tbl. Degenerate cell-less tables reject loudly.
 */
function resolveCommentHost(targetNode: Node): Element {
  if (targetNode.type !== 'table') return targetNode.xml;
  const firstRow = tableRows(targetNode.xml)[0] ?? null;
  const firstCell = firstRow ? rowCells(firstRow)[0] ?? null : null;
  if (!firstCell) {
    throw new Error(
      `Cannot comment on table node '${targetNode.id}': table has no rows/cells to host the comment. Remedy: target a paragraph node id from inspect_document.`
    );
  }
  let firstPara = firstDirectChild(firstCell, 'w:p');
  if (!firstPara) {
    firstPara = createWordElement(firstCell.ownerDocument, 'w:p');
    firstCell.insertBefore(firstPara, firstCell.firstChild);
  }
  return firstPara;
}

/**
 * The comment writer adds its relationships (comments, commentsExtended, people) straight to
 * document.xml.rels. Publish them to ast.relationships too, because the image and note
 * allocators pick the next free id from that map: without this, a later insert in the same
 * batch reuses an id the comment part already holds ('rId2' ID conflicts).
 */
function publishPackageRelationships(ast: DocumentAST, parser: DocxParser): void {
  const relsXml = parser.getZipAdapter().readTextOrNull('word/_rels/document.xml.rels');
  if (!relsXml) return;
  const doc = new DOMParser().parseFromString(relsXml, 'text/xml');
  const rels = relationshipElements(doc);
  for (let i = 0; i < rels.length; i++) {
    const rel = rels[i] as Element;
    const id = rel.getAttribute('Id');
    if (!id || Object.prototype.hasOwnProperty.call(ast.relationships, id)) continue;
    ast.relationships[id] = {
      type: rel.getAttribute('Type') ?? '',
      target: rel.getAttribute('Target') ?? '',
      targetMode: rel.getAttribute('TargetMode') === 'External' ? 'External' : 'Internal',
    };
  }
}

export function executeComment(op: CommentOperation, ast: DocumentAST, parser: DocxParser): void {
  const zipAdapter = parser.getZipAdapter();
  const author = resolveDeterministicAuthor(op.author, ast.settings.defaultAuthor);

  if (op.operation === 'insert') {
    const targetNode: Node | undefined = findNode(ast, op.target);

    if (!targetNode) {
      throw new Error(`Node ${op.target} not found in AST`);
    }

    validateVersion(targetNode, op.expectedVersion);
    if (!op.text) throw new Error('E_VALIDATION: A comment requires text.');
    addComment(zipAdapter, resolveCommentHost(targetNode), author, op.text, op.date);
    publishPackageRelationships(ast, parser);
    
    targetNode.version += 1;
    targetNode.metadata.hasComment = true;
  } else if (op.operation === 'reply') {
    const targetNode: Node | undefined = findNode(ast, op.target);

    let parentCommentId: number;
    if (targetNode) {
      const foundId = findLastTopLevelCommentId(zipAdapter, resolveCommentHost(targetNode));
      if (foundId === null) {
        throw toError(
          'E_VALIDATION',
          `Node ${op.target} has no comment to reply to.`,
          'Target a paragraph that carries comments or pass a comment id such as 3 or comment:3.'
        );
      }
      parentCommentId = foundId;
    } else if (COMMENT_TARGET.test(op.target)) {
      parentCommentId = commentIdOf(op.target);
    } else {
      throw toError(
        'E_VALIDATION',
        `Invalid parent for reply: '${op.target}' is neither a comment id nor a node id.`,
        'Target a paragraph node id from inspect_document or pass a comment id such as 3 or comment:3.'
      );
    }

    if (!op.text) throw new Error('E_VALIDATION: A reply requires text.');
    const replyId = addCommentReply(zipAdapter, parentCommentId, author, op.text, op.date);
    publishPackageRelationships(ast, parser);
    anchorCommentReply(parser.getDocumentDom(), parentCommentId, replyId);
  } else if (op.operation === 'resolve' || op.operation === 'unresolve') {
    if (!COMMENT_TARGET.test(op.target)) throw new Error(COMMENT_TARGET_MESSAGE);
    setCommentResolved(zipAdapter, commentIdOf(op.target), op.operation === 'resolve');
  } else if (op.operation === 'delete') {
    if (!COMMENT_TARGET.test(op.target)) throw new Error(COMMENT_TARGET_MESSAGE);
    deleteCommentThread(zipAdapter, parser.getDocumentDom(), commentIdOf(op.target));
    for (const section of ast.sections) for (const node of section.nodes) {
      if (node.metadata.hasComment && node.xml.getElementsByTagNameNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'commentReference').length === 0) {
        node.metadata.hasComment = false;
        node.version += 1;
      }
    }
  }
}
