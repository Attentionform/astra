import { writeParagraphText } from '../ooxml/run-model';
import { createWordElement } from '../ooxml/ns';
import { DocumentAST, Node } from '../ast';
import { BaseOperation, validateVersion, findNode } from './base';
import { resolveRevisionStamp } from '../ooxml/track-changes-emitter';
import { normalizeLineEnds } from '../ooxml/paragraph-text';
import { RPR_CHILD_ORDER, sortChildrenBySchema } from '../ooxml/schema-order';
import { parseFontSize } from '../operation-schema';
import { takeRevisionId } from '../ooxml/revision-ids';
import { DOCUMENT_TARGET, executeFindReplace } from './replace-find';

/**
 * Replace the text of a node and keep its style (`action: 'replace'`). With `trackChanges` the change is recorded as a tracked change.
 */
export interface ReplaceOperation extends BaseOperation {
  action: 'replace';
  target: string;
  text: string;
  /**
   * Replace only this text instead of the whole paragraph; `text` is what takes its place. With several matches, `occurrence` (from 1) picks one and
   * `all` takes every one. `matchCase` is on unless set to false. The target can be a paragraph, a table cell, a table or `document`.
   */
  find?: string;
  occurrence?: number;
  all?: boolean;
  matchCase?: boolean;
  preserveFormatting?: boolean;
  trackChanges?: boolean;
  author?: string;
  date?: string;
  resetStyle?: boolean;
  /** Lets the edit replace a field, such as a page reference, with plain text. Without it such an edit is refused. */
  removeFields?: boolean;
  fontSize?: number | string;
  sz?: number | string;
  params?: Record<string, unknown>;
}

/**
 * What a replace operation reports. `warnings` are advice, and `revisionIds` are the tracked changes that it made.
 */
export interface ReplaceOperationResult {
  /** Advisory warnings (e.g. dropped note references). Ops still apply; never a failure. */
  warnings: string[];
  revisionIds?: number[];
}

export function executeReplace(op: ReplaceOperation, ast: DocumentAST): ReplaceOperationResult {
  // OP-16: accept args nested under params:{} or flat (mirrors table.ts pick).
  const raw = (op.params || {}) as Record<string, unknown>;
  const pick = <T>(key: string, flat: T | undefined): T | undefined =>
    raw[key] !== undefined ? (raw[key] as T) : flat;
  const resolvedTarget = String(pick('target', op.target) ?? op.target ?? '');
  const resolvedText = String(pick('text', op.text) ?? op.text ?? '');
  // Preserve-or-carry is the default: a replace without flags keeps the
  // target paragraph's run formatting on the rewritten text. An explicit
  // preserveFormatting:false opts out (legacy strip behavior); resetStyle
  // also strips. This matches the tracked path (emitTrackedReplace always
  // carries the first run's properties) and the style op merge rule
  // (explicit properties win, everything else is carried).
  const rawPreserve = pick('preserveFormatting', op.preserveFormatting);
  const resolvedPreserve = rawPreserve === undefined ? true : Boolean(rawPreserve);
  const resolvedReset = pick('resetStyle', op.resetStyle) === true;
  const rawSz = pick('fontSize', op.fontSize) ?? pick('sz', op.sz);
  const resolvedSz = parseFontSize(rawSz as number | string | undefined);
  const find = pick('find', op.find);
  if (find !== undefined) {
    if (rawPreserve === false || resolvedReset || rawSz !== undefined) {
      throw Object.assign(
        new Error("E_VALIDATION: replace with 'find' keeps the formatting of the text around the match, so preserveFormatting:false, resetStyle and fontSize do not apply."),
        { code: 'E_VALIDATION', retryable: false, remedy: "Replace the match first, then change its look with action 'style' and match." }
      );
    }
    const explicit = pick('trackChanges', op.trackChanges);
    const tracked = explicit !== undefined ? explicit === true : ast.settings.trackChanges === true;
    const stampFor = resolveRevisionStamp(pick('author', op.author), pick('date', op.date), ast.settings.defaultAuthor);
    return executeFindReplace(ast, {
      target: resolvedTarget,
      find: String(find),
      text: normalizeLineEnds(resolvedText),
      ...(pick('occurrence', op.occurrence) !== undefined ? { occurrence: Number(pick('occurrence', op.occurrence)) } : {}),
      all: pick('all', op.all) === true,
      matchCase: pick('matchCase', op.matchCase) !== false,
      tracked,
      edit: { tracked, ...stampFor, nextId: () => takeRevisionId(ast) },
    });
  }
  if (resolvedTarget === DOCUMENT_TARGET) {
    throw Object.assign(new Error("E_VALIDATION: target 'document' needs 'find': replacing the whole document text is not supported."), {
      code: 'E_VALIDATION', retryable: false, remedy: "Pass find with the text to replace, for example { action: 'replace', target: 'document', find: 'old', all: true, text: 'new' }.",
    });
  }
  const targetNode: Node | undefined = findNode(ast, resolvedTarget);

  // Unknown targets must fail loudly: silently retargeting node[0] corrupted
  // unrelated paragraphs whenever callers passed stale ids.

  if (!targetNode) {
    throw new Error(`Node ${resolvedTarget} not found in AST`);
  }

  validateVersion(targetNode, op.expectedVersion);

  if (!targetNode.xml || (targetNode.xml as Element).tagName !== 'w:p') {
    throw Object.assign(
      new Error(`E_VALIDATION: replace operation only supports paragraph nodes ('w:p'), got '${(targetNode.xml as Element)?.tagName || 'unknown'}'. For a table cell, target '<tableId>:r<row>c<col>' (1-based, as inspect prints the grid) or use action: 'table' with operation: 'updateCell'.`),
      { code: 'E_VALIDATION', retryable: false, remedy: "Target a paragraph node id from inspect (e.g. { action: 'replace', target: '<paraId>', text: '...' })." }
    );
  }

  // A picture, chart or equation node is an object, not text: replacing its "text"
  // used to delete the object. Refuse and name the operation that edits it.
  if (targetNode.type === 'image' || targetNode.type === 'chart' || targetNode.type === 'chart3d' || targetNode.type === 'equation') {
    throw Object.assign(
      new Error(`E_VALIDATION: replace changes paragraph text, but '${targetNode.id}' is a ${targetNode.type} node; replacing it would delete it.`),
      {
        code: 'E_VALIDATION',
        retryable: false,
        remedy: "Use the operation for that node: action 'image' (resize, setAltText, setCaption, delete), action 'chart' operation 'update', or action 'equation' operation 'replace'. To remove it, use action 'delete'.",
      }
    );
  }

  const paragraph = targetNode.xml as Element;
  const plain = !resolvedPreserve || resolvedReset;
  if (plain) {
    // Explicit style stripping cannot authorize deletion of document history
    // or of structures whose text is not an ordinary paragraph run.
    const protectedNames = new Set([
      'ins', 'del', 'moveFrom', 'moveTo', 'fldChar', 'fldSimple', 'instrText',
      'sdt', 'oMath', 'oMathPara',
    ]);
    const protectedElement = Array.from(paragraph.getElementsByTagName('*')).find(el =>
      protectedNames.has(el.localName || el.tagName.split(':').pop() || '')
    );
    if (protectedElement) {
      throw Object.assign(new Error(
        `E_VALIDATION: replace with preserveFormatting:false or resetStyle:true would remove ${protectedElement.tagName} history or structure. ` +
        'Edit the surrounding text with the default preserveFormatting behavior, or delete and insert the paragraph explicitly.'
      ), {code:'E_VALIDATION', retryable:false});
    }

    // Replace rewrites the runs of a paragraph, but inline math is not a run: it would stay behind, cut off from
    // the sentence around it, so refuse and say what to do instead.
    const mathEl = targetNode.xml as Element;
    if (mathEl.getElementsByTagName('m:oMath').length > 0 || mathEl.getElementsByTagName('m:oMathPara').length > 0) {
      throw Object.assign(
        new Error(`E_VALIDATION: Paragraph '${targetNode.id}' contains math; replace would detach it from its sentence.`),
        {
          code: 'E_VALIDATION',
          retryable: false,
          remedy: "Change an equation with action 'equation' operation 'replace', or delete the paragraph and insert a new one. To change only part of the text, use replace with find; the equation stays where it is.",
        }
      );
    }
  }

  // Follow the live document setting; an explicit per-op flag wins. Tracking applies from the first edit.
  const explicitTrack = pick('trackChanges', op.trackChanges);
  const trackOn = explicitTrack !== undefined ? explicitTrack === true : ast.settings.trackChanges === true;
  const stamp = resolveRevisionStamp(pick('author', op.author), pick('date', op.date), ast.settings.defaultAuthor);
  let text = normalizeLineEnds(resolvedText);
  const warnings: string[] = [];
  // inspect shows a paragraph that holds only a break as [Page Break], not as text the caller could repeat.
  const held = targetNode.metadata.text;
  if (/^[\f\v]+$/.test(held) && text && !/[\f\v]/.test(text)) {
    text = held + text;
    warnings.push(`'${targetNode.id}' holds a page or column break; the break was kept and the new text follows it. To remove the break, use action 'delete'.`);
  }
  const revisionIds = writeParagraphText(
    paragraph,
    text,
    {
      tracked: trackOn,
      ...stamp,
      plain,
      fields: pick('removeFields', op.removeFields) === true ? 'replace' : undefined,
      notes: warnings,
      nextId: () => takeRevisionId(ast),
    },
    targetNode.metadata.text,
  );
  if (trackOn && revisionIds.length) targetNode.metadata.hasTrackedChanges = true;
  if (resolvedSz !== undefined) applyRunFontSize(paragraph, resolvedSz);
  targetNode.metadata.text = text;
  targetNode.version += 1;
  return { warnings, ...(revisionIds.length ? { revisionIds } : {}) };
}

function applyRunFontSize(pNode: Element, hps: number): void {
  const doc = pNode.ownerDocument;
  if (!doc) return;
  for (const r of Array.from(pNode.getElementsByTagName('w:r'))) {
    // A deleted run keeps its formatting, so that rejecting the deletion brings it back.
    if ((r.parentNode as Element | null)?.tagName === 'w:del') continue;
    let rPr = r.getElementsByTagName('w:rPr')[0];
    if (!rPr) {
      rPr = createWordElement(doc, 'w:rPr');
      r.insertBefore(rPr, r.firstChild);
    }
    let szEl = rPr.getElementsByTagName('w:sz')[0];
    if (!szEl) {
      szEl = createWordElement(doc, 'w:sz');
      rPr.appendChild(szEl);
    }
    szEl.setAttribute('w:val', String(hps));

    let szCsEl = rPr.getElementsByTagName('w:szCs')[0];
    if (!szCsEl) {
      szCsEl = createWordElement(doc, 'w:szCs');
      rPr.appendChild(szCsEl);
    }
    szCsEl.setAttribute('w:val', String(hps));
    // Explicit size lands wherever it was appended; re-sort to the ECMA-376
    // run-property sequence (w:sz/w:szCs sit before highlight/underline) so
    // the merged properties stay schema-ordered before the save normalizer.
    sortChildrenBySchema(rPr, RPR_CHILD_ORDER);
  }
}

/**
 * Untracked replace of a paragraph's text. Only what differs changes, so each part keeps its own formatting; with
 * `preserveFormatting` false or `resetStyle` true all of the text is written anew without run formatting.
 */
export function replaceText(node: Element, newText: string, preserveFormatting: boolean, fontSize?: number | string, resetStyle?: boolean): ReplaceOperationResult {
  if (node.tagName !== 'w:p') return { warnings: [] };
  const warnings: string[] = [];
  writeParagraphText(node, newText, {
    tracked: false, author: '', date: '', nextId: () => 0, notes: warnings,
    plain: !preserveFormatting || resetStyle === true,
  });
  const hps = parseFontSize(fontSize);
  if (hps !== undefined) applyRunFontSize(node, hps);
  return { warnings };
}
