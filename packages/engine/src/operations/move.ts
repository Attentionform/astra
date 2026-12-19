import { DocumentAST, Node, Section } from '../ast';
import { BaseOperation, validateVersion } from './base';
import { DocxParser } from '../parser';
import { insertIntoSection } from '../parser/sections';
import { revisionStampOf, trackingRequested } from '../tracking-policy';
import { addMoveRange, markMovedContent, type RevisionContext } from '../ooxml/tracked-marks';
import { takeRevisionId } from '../ooxml/revision-ids';
import { movedFromId } from '../ooxml/word-ids';
import { W14_NS } from '../parser/para-ids';

/**
 * Move one or more nodes next to another node (`action: 'move'`). `anchor` is the node and `position` says on which side.
 */
export interface MoveOperation extends BaseOperation {
  action: 'move';
  target: string | string[];
  anchor: string;
  position: 'before' | 'after';
  params?: Record<string, unknown>;
}

export function executeMove(op: MoveOperation, ast: DocumentAST, _parser?: DocxParser): { revisionIds: number[] } | void {
  void _parser;
  // OP-16: accept args nested under params:{} or flat on the operation (mirrors table.ts pick).
  const raw = (op.params || {}) as Record<string, unknown>;
  const pick = <T>(key: string, flat: T | undefined): T | undefined =>
    raw[key] !== undefined ? (raw[key] as T) : flat;
  const resolvedTarget = (pick('target', op.target) ?? op.target) as string | string[];
  const resolvedAnchor = String(pick('anchor', op.anchor) ?? op.anchor ?? '');
  const resolvedPosition = (pick('position', op.position) ?? op.position ?? 'after') as 'before' | 'after';
  const targets = Array.isArray(resolvedTarget) ? resolvedTarget : (resolvedTarget ? [resolvedTarget] : []);
  if (targets.length === 0) throw new Error("Move operation requires at least one target");

  if (targets.includes(resolvedAnchor)) {
    throw new Error("Cannot move a node relative to itself");
  }

  const nodesToMove: { node: Node, section: Section, index: number }[] = [];

  // Tracking: a moved paragraph is recorded as Word does, with its old place kept as moveFrom and its new place as
  // moveTo. A table has no such form (Word records moving one as deleting and inserting its rows), so it is refused.
  const tracked = trackingRequested(op, ast.settings.trackChanges);
  const stamp = revisionStampOf(op, ast.settings.defaultAuthor);
  const ctx: RevisionContext = { author: stamp.author, date: stamp.date, next: () => takeRevisionId(ast) };
  const revisionIds: number[] = [];
  // The moved-from copy left at each target's old place, by target index.
  const ghosts: (Element | undefined)[] = [];
  // Targets that follow each other in the file, in the order given, move as one block with one pair of ranges, as
  // Word records a cut and paste of several paragraphs (Word lists such a move as 2 changes, not 2 per paragraph).
  const blockOf: number[] = [];
  if (tracked) {
    const all = ast.sections.flatMap(section => section.nodes);
    const xmlOf = (id: string) => all.find(n => n.id === id)?.xml as Element | undefined;
    const nextElement = (el: Element): Element | null => {
      let next = el.nextSibling;
      while (next && next.nodeType !== 1) next = next.nextSibling;
      return next as Element | null;
    };
    targets.forEach((target, i) => {
      const found = all.find(n => n.id === target);
      if (found && (found.xml as Element).tagName !== 'w:p') {
        throw new Error(`E_VALIDATION: move of ${found.type} node '${target}' under trackChanges:true is not supported: Word records moving a table as deleting and inserting its rows. Remedy: re-run with trackChanges:false to move it outright.`);
      }
      const previous = i > 0 ? xmlOf(targets[i - 1]) : undefined;
      const own = xmlOf(target);
      blockOf.push(previous && own && nextElement(previous) === own ? blockOf[i - 1] : i === 0 ? 0 : blockOf[i - 1] + 1);
    });
  }

  // 1. Detach targets
  for (const [targetIndex, target] of targets.entries()) {
    let found = false;
    for (const section of ast.sections) {
      const index = section.nodes.findIndex(n => n.id === target);
      if (index !== -1) {
        const node = section.nodes[index];
        validateVersion(node, op.expectedVersion);
        nodesToMove.push({ node, section, index });
        
        // Remove from DOM temporarily
        const parent = node.xml.parentNode;
        const next = node.xml.nextSibling;
        parent?.removeChild(node.xml);
        // Remove from AST
        section.nodes.splice(index, 1);
        if (tracked && parent) {
          // The old place stays in the document as the moved-from copy.
          const ghost = (node.xml as Element).cloneNode(true) as Element;
          ghost.removeAttribute('data-astra-id');
          for (const attr of ['w14:paraId', 'w14:textId']) ghost.removeAttribute(attr);
          parent.insertBefore(ghost, next);
          ghosts[targetIndex] = ghost;
          const taken = new Set(ast.sections.flatMap(sec => sec.nodes.map(n => n.id)));
          let ghostId = `${node.id}_from`;
          for (let n = 2; taken.has(ghostId); n++) ghostId = `${node.id}_from${n}`;
          ghost.setAttribute('data-astra-id', ghostId);
          const own = (node.xml as Element).getAttribute('w14:paraId');
          if (own && !ast.sections.some((sec) => sec.nodes.some((other) => (other.xml as Element).getAttribute('w14:paraId') === movedFromId(own)))) {
            ghost.setAttributeNS(W14_NS, 'w14:paraId', movedFromId(own));
            ghost.setAttributeNS(W14_NS, 'w14:textId', '77777777');
          }
          section.nodes.splice(index, 0, { ...node, id: ghostId, xml: ghost as never, metadata: { ...node.metadata, hasTrackedChanges: true }, version: 1 });
        }
        found = true;
        break;
      }
    }
    if (!found) throw new Error(`Target node ${target} not found`);
  }

  // 2. Find anchor and attach
  let anchorSection: Section | null = null;
  let anchorIndex = -1;
  let anchorNode: Node | undefined;

  for (const section of ast.sections) {
    anchorIndex = section.nodes.findIndex(n => n.id === resolvedAnchor);
    if (anchorIndex !== -1) {
      anchorSection = section;
      anchorNode = section.nodes[anchorIndex];
      break;
    }
  }

  if (!anchorNode || !anchorSection) throw new Error(`Anchor node ${resolvedAnchor} not found`);

  // Insert backwards if position is 'before' to maintain original target order
  const insertIndex = resolvedPosition === 'before' ? anchorIndex : anchorIndex + 1;
  
  for (const { node } of nodesToMove) {
    // Insert into DOM
    if (resolvedPosition === 'before') {
      anchorNode.xml.parentNode?.insertBefore(node.xml, anchorNode.xml);
    } else {
      // To keep correct order when inserting multiple nodes after an anchor,
      // we insert after the anchor and then advance the anchor reference.
      anchorNode.xml.parentNode?.insertBefore(node.xml, anchorNode.xml.nextSibling);
      anchorNode = node; // Move anchor forward
    }
    node.version += 1;
  }

  if (tracked) {
    // Both copies of a block are in place now; each block gets its marks and one pair of ranges with one name.
    const blocks = new Map<number, number[]>();
    nodesToMove.forEach((_, i) => blocks.set(blockOf[i], [...(blocks.get(blockOf[i]) ?? []), i]));
    for (const members of blocks.values()) {
      const name = `move${takeRevisionId(ast)}`;
      const from = members.map(i => ghosts[i]).filter((g): g is Element => !!g);
      for (const ghost of from) revisionIds.push(...markMovedContent(ghost, 'moveFrom', ctx));
      if (from.length) addMoveRange(from[0], from[from.length - 1], 'moveFrom', name, ctx);
      const to = members.map(i => nodesToMove[i].node);
      for (const node of to) {
        revisionIds.push(...markMovedContent(node.xml as Element, 'moveTo', ctx));
        node.metadata.hasTrackedChanges = true;
      }
      addMoveRange(to[0].xml as Element, to[to.length - 1].xml as Element, 'moveTo', name, ctx);
    }
  }

  // Insert into AST, all at once and in order. After a section's break
  // paragraph is the start of the next section, as in the file.
  insertIntoSection(ast.sections, anchorSection, insertIndex, nodesToMove.map(({ node }) => node));
  if (revisionIds.length) return { revisionIds };
}
