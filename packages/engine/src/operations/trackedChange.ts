import { buildRunModel, applyChunks } from '../ooxml/run-model';
import { findNode, parseCellAddress, validateVersion } from './base';
import { createWordElement, stampRevision } from '../ooxml/ns';
import type { RevisionResolution } from '../ooxml/revisions';
import { DocumentAST } from '../ast';
import { BaseOperation } from './base';
import { DocxParser } from '../parser';
import { resolveRevisionStamp } from '../ooxml/track-changes-emitter';
import { PPR_CHILD_ORDER, sortChildrenBySchema } from '../ooxml/schema-order';
import { takeRevisionId } from '../ooxml/revision-ids';
import { ownInsertedParagraphVanishes } from '../ooxml/revision-nesting';

/**
 * Accept or reject tracked changes, or insert or delete text as a tracked change (`action: 'trackedChange'`). `accept` and `reject` take `ids`, `author` or `target` to pick which changes. `acceptAll` and `rejectAll` take none of them and resolve every change.
 */
export interface TrackedChangeOperation extends BaseOperation {
  action: 'trackedChange';
  operation: 'acceptAll' | 'rejectAll' | 'accept' | 'reject' | 'insert' | 'delete';
  ids?: number[];
  target?: string;
  text?: string;
  occurrence?: number;
  author?: string;
  date?: string;
}

/** The cell that an address such as `t_3F2A9C1B:r2c3` names (one paragraph of it with `:p2`); undefined for any other target. */
function cellElement(ast: DocumentAST, target: string): Element | undefined {
  const address = parseCellAddress(target);
  if (!address) return undefined;
  // Refuses an address that the table does not have, saying which rows and columns it has.
  const node = findNode(ast, address.para === undefined ? `${target}:p1` : target);
  if (!node) return undefined;
  const paragraph = node.xml as Element;
  return address.para === undefined ? (paragraph.parentNode as Element) : paragraph;
}

export function executeTrackedChange(op: TrackedChangeOperation, ast: DocumentAST, parser: DocxParser): RevisionResolution | { revisionIds: number[] } | void {
  const { author, date } = resolveRevisionStamp(op.author, op.date, ast.settings.defaultAuthor);

  if (op.operation === 'acceptAll') {
    if (op.ids !== undefined || op.author !== undefined || op.target !== undefined) {
      throw Object.assign(new Error("E_VALIDATION: Operation 'acceptAll' does not accept selection filters ('ids', 'author', 'target'). Use operation: 'accept' for selective resolution."), { code: 'E_VALIDATION', retryable: false });
    }
    return parser.resolvePackageRevisions('accept');
  } else if (op.operation === 'rejectAll') {
    if (op.ids !== undefined || op.author !== undefined || op.target !== undefined) {
      throw Object.assign(new Error("E_VALIDATION: Operation 'rejectAll' does not accept selection filters ('ids', 'author', 'target'). Use operation: 'reject' for selective resolution."), { code: 'E_VALIDATION', retryable: false });
    }
    return parser.resolvePackageRevisions('reject');
  } else if (op.operation === 'accept' || op.operation === 'reject') {
    const element = op.target !== undefined ? cellElement(ast, op.target) : undefined;
    return parser.resolvePackageRevisions(op.operation, element ? { ids: op.ids, author: op.author, element } : { ids: op.ids, author: op.author, nodeId: op.target });
  } else if (op.operation === 'insert') {
    if (!op.target) {
      throw new Error('Tracked change "insert" requires a "target" node ID.');
    }
    if (typeof op.text !== 'string') {
      throw new Error('Tracked change "insert" requires "text" string content.');
    }
    const node = findNode(ast, op.target);
    if (node) validateVersion(node, op.expectedVersion);
    const id = ast.nextChangeId;
    parser.insertTrackedChange(op.target, op.text, author, date, undefined, () => takeRevisionId(ast));
    if (node && (node.xml as Element).tagName === 'w:p') {
      node.metadata.text += op.text;
      node.metadata.hasTrackedChanges = true;
      node.version += 1;
    }
    return {revisionIds:[id]};
  } else if (op.operation === 'delete') {
    if (!op.target) {
      throw new Error('Tracked change "delete" requires a "target" node ID.');
    }
    const node = findNode(ast, op.target);
    if (!node || !node.xml || (node.xml as Element).tagName !== 'w:p') {
      throw Object.assign(
        new Error(
          `E_VALIDATION: Tracked deletion requires a paragraph target ('w:p'), got '${node ? (node.xml as Element)?.tagName || node.type : 'not found'}'. ` +
          `Remedy: delete contained paragraphs individually for paragraph-level (w:del) revisions, or use action 'delete' without tracking to remove the node.`
        ),
        {
          code: 'E_VALIDATION',
          retryable: false,
          remedy: "Delete contained paragraphs individually for paragraph-level revisions, or delete the node outright.",
        }
      );
    }
    validateVersion(node, op.expectedVersion);
    const paragraph = node.xml as Element;
    if (op.text === undefined) {
      const pPr = Array.from(paragraph.childNodes).find(n => n.nodeType === 1 && (n as Element).tagName === 'w:pPr') as Element | undefined;
      const rPr = pPr && Array.from(pPr.childNodes).find(n => n.nodeType === 1 && (n as Element).tagName === 'w:rPr') as Element | undefined;
      if (rPr && Array.from(rPr.childNodes).some(n => n.nodeType === 1 && (n as Element).tagName === 'w:del')) {
        throw new Error('E_VALIDATION: The paragraph mark is already deleted by a tracked change; resolve it before deleting the paragraph.');
      }
    }
    const model = buildRunModel(paragraph, node.metadata.text);
    if (op.text === '') throw new Error('E_VALIDATION: text must not be empty; omit it to delete the paragraph.');
    let at = 0;
    let length = model.text.length;
    if (op.text !== undefined) {
      const hits: number[] = [];
      for (let i = 0; i <= model.text.length - op.text.length; i++) if (model.text.startsWith(op.text, i)) hits.push(i);
      if (!hits.length) throw new Error('E_VALIDATION: text not found in paragraph.');
      if (hits.length > 1 && op.occurrence === undefined) throw new Error(`E_VALIDATION: text occurs ${hits.length} times; provide occurrence.`);
      if (op.occurrence !== undefined && op.occurrence > hits.length) throw new Error('E_VALIDATION: occurrence is out of range.');
      at = hits[(op.occurrence ?? 1) - 1];
      length = op.text.length;
    }
    const chunks: {type:'equal'|'delete';text:string}[] = [
      {type:'equal',text:model.text.slice(0,at)},
      {type:'delete',text:model.text.slice(at,at+length)},
      {type:'equal',text:model.text.slice(at+length)},
    ];
    const revisionIds = applyChunks(model, chunks, {tracked:true, author, date, nextId:()=>takeRevisionId(ast), includeEmptyFields:op.text === undefined, allowObjectDelete:op.text === undefined, fields:'delete'});
    if (op.text === undefined) {
      const doc = paragraph.ownerDocument!;
      let pPr = Array.from(paragraph.childNodes).find(n => n.nodeType === 1 && (n as Element).tagName === 'w:pPr') as Element | undefined;
      if (!pPr) { pPr = createWordElement(doc, 'w:pPr'); paragraph.insertBefore(pPr, paragraph.firstChild); }
      let rPr = Array.from(pPr.childNodes).find(n => n.nodeType === 1 && (n as Element).tagName === 'w:rPr') as Element | undefined;
      if (!rPr) { rPr = createWordElement(doc, 'w:rPr'); pPr.appendChild(rPr); sortChildrenBySchema(pPr, PPR_CHILD_ORDER); }
      const mark = createWordElement(doc, 'w:del');
      const id = takeRevisionId(ast); revisionIds.push(id);
      stampRevision(mark, id, author, date);
      rPr.insertBefore(mark, rPr.firstChild);
      // A paragraph this author inserted and now deletes was never anyone else's: it goes without a trace, as in Word.
      if (ownInsertedParagraphVanishes(paragraph, author)) {
        const index = ast.sections.map(section => section.nodes.findIndex(n => n.id === op.target));
        const at = index.findIndex(i => i !== -1);
        if (at !== -1) {
          ast.sections[at].nodes.splice(index[at], 1);
          ast.sections[at].version += 1;
        }
        parser.removeFromNodeMap(op.target);
        return { revisionIds: [] };
      }
    }
    node.metadata.text = model.text.slice(0,at) + model.text.slice(at+length);
    node.metadata.hasTrackedChanges = true;
    node.version += 1;
    return { revisionIds };
  } else {
    throw new Error(
      `Unsupported trackedChange operation: ${op.operation}. ` +
      `Supported: acceptAll, rejectAll, insert, delete. ` +
      `Re-read the current structure with inspect_document and retry with a supported operation.`
    );
  }
}

