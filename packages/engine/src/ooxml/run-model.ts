import { ommlToLatex } from './omml';
import { closedBlockControl, dropPlaceholderStyle, hasPlaceholderStyle, isEditableTextControl, placeholderControlsOf, settleFilledControls } from './placeholder-text';
import { settleNestedRevisions } from './revision-nesting';
import { cellParagraphs } from './cell-paragraphs';
import { WORD_NS, createWordElement, stampRevision } from './ns';
import { wordDiff } from './track-changes-emitter';
import {NO_BREAK_HYPHEN, SOFT_HYPHEN, appendRunText, characterOf, markRunDeleted, normalizeLineEnds, runText, visibleText} from './paragraph-text';

type DiffChunk = { type: 'equal' | 'delete' | 'insert'; text: string };
interface Segment { run: Element; start: number; end: number }
interface Opaque { kind: 'field' | 'math' | 'sdt' | 'object' | 'ruby'; start: number; end: number; elements: Element[] }
/**
 * Something with a place in the paragraph but no characters: a picture or note mark (`object`), or the start or end
 * of a comment, bookmark or permission range. A replacement leaves it between the same unchanged neighbours.
 */
interface Anchor { element: Element; at: number; opens: boolean; object: boolean; picture?: boolean }
export interface RunModel { paragraph: Element; segments: Segment[]; opaque: Opaque[]; text: string; anchors: Anchor[];
  /** The element of every symbol character the paragraph holds. */
  symbols: Map<string, Element>;
  skipTextBoxes?: boolean }
export interface RunEditOptions { tracked: boolean; author: string; date: string; nextId: () => number; includeEmptyFields?: boolean;
  /** A tracked delete of the whole paragraph may wrap a run that holds a text box or drawing that contains text. */
  allowObjectDelete?: boolean;
  /** Exclude text inside anchored text boxes (`w:txbxContent`) so find/replace edits them as paragraphs of their own. */
  skipTextBoxes?: boolean;
  /**
   * What may happen to a field (a page number, a date, a cross-reference). By default nothing: an edit that reaches one
   * is refused. 'delete' lets a field go when all of its text is deleted. 'replace' lets a change that reaches a field
   * turn all of it into plain text.
   */
  fields?: 'delete' | 'replace';
  /** New text takes no run formatting. */
  plain?: boolean;
  /** Receives advice for the caller about what the edit could not keep in place. */
  notes?: string[];
  /** The pieces of the old text the caller asked to replace, when it named them. */
  asked?: readonly { start: number; end: number }[] }

const kids = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);
const name = (el: Element): string => el.localName || el.tagName.split(':').pop() || '';
const propertiesOf = (run: Element): Element | undefined => kids(run).find(el => name(el) === 'rPr');
const PICTURES = new Set(['drawing', 'pict', 'object', 'AlternateContent']);
/** A run child that takes a place but is neither text nor a layout hint. */
const isObjectPart = (el: Element): boolean => characterOf(el) === null && name(el) !== 'lastRenderedPageBreak';

/**
 * Copy of a run's properties for a run that continues the same text (one half of a split). A tracked formatting
 * change (w:rPrChange) is a revision with its own id, so each copy gets a fresh id and the file keeps unique ids.
 * Author, date and the old properties stay: the same formatting change now covers each part.
 */
function copyProperties(properties: Element, nextId: () => number): Element {
  const copy = properties.cloneNode(true) as Element;
  for (const change of Array.from(copy.childNodes)) {
    if (change.nodeType === 1 && name(change as Element) === 'rPrChange') (change as Element).setAttributeNS(WORD_NS, 'w:id', String(nextId()));
  }
  return copy;
}

/** After one run was split into `parts`, gives the pending formatting change of every part but the first a new id. */
export function renumberSplitRuns(parts: Element[], nextId: () => number): void {
  for (const part of parts.slice(1)) {
    for (const properties of kids(part).filter(el => name(el) === 'rPr')) {
      for (const change of kids(properties)) if (name(change) === 'rPrChange') change.setAttributeNS(WORD_NS, 'w:id', String(nextId()));
    }
  }
}

/** Copy of a run's properties for new text: the new text was not reformatted by a reviewer, so no formatting change is carried over. */
function propertiesForNewText(properties: Element, stillPrompt = false): Element {
  const copy = properties.cloneNode(true) as Element;
  for (const change of Array.from(copy.childNodes)) {
    if (change.nodeType === 1 && name(change as Element) === 'rPrChange') copy.removeChild(change);
  }
  // Text that takes the place of a placeholder is ordinary text; text that changes part of one leaves a prompt to fill.
  if (!stillPrompt) dropPlaceholderStyle(copy);
  return copy;
}

const SAFE_ATOMS = new Set([
  'tab', 'br', 'cr', 'drawing', 'pict', 'object',
  'footnoteReference', 'endnoteReference', 'commentReference',
  'AlternateContent', 'lastRenderedPageBreak', 'noBreakHyphen', 'softHyphen', 'sym', 'ptab',
  'footnoteRef', 'endnoteRef', 'annotationRef',
  // Not allowed inside a run, but some files have them there; they keep their place like any mark.
  'bookmarkStart', 'bookmarkEnd',
  'dayShort', 'monthShort', 'yearShort', 'dayLong', 'monthLong', 'yearLong',
]);

const FIELD_SPAN = 'this paragraph holds the start or end of a field that spans paragraphs, such as a table of contents; edit text outside the field, or update the field in Word';
const PARTIAL_MOVE = 'this paragraph holds part of a tracked move (a partial move); accept or reject the move with trackedChange first, then edit';

const GENERIC_REMEDY = 'Remedy: edit around the affected structure or replace the paragraph explicitly.';
// Replacing the whole paragraph is refused for these two as well, so the generic remedy would send the caller in a circle.
const INLINE_OBJECT_REMEDY = 'Remedy: edit the text outside the content control or equation, delete the whole paragraph with trackChanges false, or make the change in Word.';
const SIMPLE_FIELD_REMEDY = 'Remedy: edit the text outside the field, or make the change in Word.';
// A changed span that covers only part of a field. Replacing the paragraph again would give the same span, so the remedy is to take in all of the field text.
const FIELD_CUT_REMEDY = 'Remedy: delete all of the text of the field or none of it.';
const FIELD_EDIT_REMEDY = 'Remedy: keep the text of the field as it reads, or pass removeFields: true to replace the field with plain text.';
const RUBY_REMEDY = 'Remedy: edit the text outside the ruby text, delete the whole paragraph with trackChanges false, or make the change in Word.';

/** Refuses an edit of a paragraph inside a locked or data-bound content control. */
function refuseClosedControl(paragraph: Element): void {
  const reason = closedBlockControl(paragraph);
  if (reason) unsupported(reason, 'Remedy: change the value in Word, or remove the lock or the binding of the control first.');
}

/** Refuses an edit before anything changes. `remedy` is the full sentence; `null` means the reason already says what to do. */
function unsupported(reason: string, remedy: string | null = GENERIC_REMEDY): never {
  throw Object.assign(new Error(`E_VALIDATION: Cannot edit this paragraph safely: ${reason}.${remedy ? ` ${remedy}` : ''}`), {code: 'E_VALIDATION'});
}

/** The formatting of the paragraph mark, which is what Word gives text typed into an empty paragraph. */
export function markProperties(paragraph: Element): Element | null {
  const pPr = kids(paragraph).find(el => name(el) === 'pPr');
  const rPr = pPr && kids(pPr).find(el => name(el) === 'rPr');
  if (!rPr) return null;
  const copy = rPr.cloneNode(true) as Element;
  for (const child of kids(copy)) if (['ins', 'del', 'moveFrom', 'moveTo', 'rPrChange'].includes(name(child))) copy.removeChild(child);
  return kids(copy).length ? copy : null;
}

function withoutMath(text: string, opaque: readonly Opaque[]): string {
  return opaque.filter(item => item.kind === 'math').reduceRight((out, item) => out.slice(0, item.start) + out.slice(item.end), text);
}

/**
 * The text of a paragraph that holds inline equations, in the coordinates an edit uses, and where each equation stands in it.
 * Undefined for a paragraph without one, or one that no edit can map.
 */
export function textAroundMath(paragraph: Element): { text: string; math: { start: number; end: number }[] } | undefined {
  if (paragraph.getElementsByTagName('m:oMath').length === 0) return undefined;
  try {
    const { text, opaque } = buildRunModel(paragraph);
    return { text, math: opaque.filter(item => item.kind === 'math').map(({ start, end }) => ({ start, end })) };
  } catch {
    return undefined;
  }
}

/** True when `el` contains a text box (`w:txbxContent`). */
export function hasTextBox(el: Element): boolean {
  return el.getElementsByTagName('w:txbxContent').length > 0;
}

/**
 * The paragraphs of the text boxes anchored under `root`, in order, boxes inside boxes and table cells included. A box written twice
 * (`mc:Choice` and `mc:Fallback`) counts once; deleted and moved-away boxes do not count.
 */
export function textBoxParagraphs(root: Element): Element[] {
  const out: Element[] = [];
  const walk = (el: Element, inBox: boolean): void => {
    for (let c = el.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) continue;
      const node = c as Element;
      const tag = node.tagName;
      if (tag === 'w:del' || tag === 'w:moveFrom' || tag === 'w:pPr') continue;
      if (tag === 'mc:AlternateContent') {
        const branches = Array.from(node.childNodes).filter((n): n is Element => n.nodeType === 1);
        const choice = branches.find((n) => n.tagName === 'mc:Choice');
        const before = out.length;
        if (choice) walk(choice, inBox);
        if (out.length === before) for (const other of branches) if (other !== choice) walk(other, inBox);
        continue;
      }
      if (inBox && tag === 'w:p') out.push(node);
      walk(node, inBox || tag === 'w:txbxContent');
    }
  };
  walk(root, false);
  return out;
}

/** Visible text of `el`, skipping text boxes, deletions and move-from ranges. */
function visibleTextOutsideBoxes(root: Element): string {
  let out = '';
  const walk = (el: Element): void => {
    for (let child = el.firstChild; child; child = child.nextSibling) {
      if (child.nodeType !== 1) continue;
      const node = child as Element;
      const tag = node.tagName;
      if (tag === 'w:pPr' || tag === 'w:del' || tag === 'w:moveFrom' || tag === 'w:txbxContent' || tag === 'mc:Fallback') continue;
      if (tag === 'w:t') out += node.textContent ?? '';
      else if (node.parentNode && (node.parentNode as Element).tagName === 'w:r' && characterOf(node) !== null) out += characterOf(node);
      else walk(node);
    }
  };
  walk(root);
  return out;
}

/**
 * The text of a paragraph for find-and-replace: excludes text inside anchored text boxes (`w:txbxContent`),
 * keeping inline equation coordinates when present.
 */
export function textOutsideBoxes(paragraph: Element): { text: string; math: { start: number; end: number }[] } {
  if (!hasTextBox(paragraph)) return { math: [], text: visibleText(paragraph), ...textAroundMath(paragraph) };
  try {
    const { text, opaque } = buildRunModel(paragraph, undefined, { skipTextBoxes: true });
    return { text, math: opaque.filter(item => item.kind === 'math').map(({ start, end }) => ({ start, end })) };
  } catch {
    return { text: visibleTextOutsideBoxes(paragraph), math: [] };
  }
}

/** Build a text coordinate map without mutating the document. */
export function buildRunModel(paragraph: Element, expectedText?: string, options?: { skipTextBoxes?: boolean }): RunModel {
  const skipTextBoxes = options?.skipTextBoxes === true;
  const segments: Segment[] = [];
  const opaque: Opaque[] = [];
  const anchors: Anchor[] = [];
  const symbols = new Map<string, Element>();
  let text = '';
  let field: Opaque | null = null;
  const safeAtoms = SAFE_ATOMS;
  function visit(container: Element): void {
    for (const child of kids(container)) {
      const tag = name(child);
      if (tag === 'r') {
        const parts = kids(child).filter(el => name(el) !== 'rPr');
        const begin = parts.some(el => name(el) === 'fldChar' && el.getAttribute('w:fldCharType') === 'begin');
        const end = parts.some(el => name(el) === 'fldChar' && el.getAttribute('w:fldCharType') === 'end');
        if (begin) {
          if (field) unsupported('nested fields are unsupported');
          field = {kind:'field', start:text.length, end:text.length, elements:[]};
        }
        if (field) {
          field.elements.push(child);
          text += runText(child);
          if (end) { field.end = text.length; opaque.push(field); field = null; }
          continue;
        }
        if (parts.some(el => name(el) === 'fldChar' || name(el) === 'instrText')) unsupported(FIELD_SPAN, null);
        if (parts.some(el => name(el) === 'ruby')) {
          // Ruby text (furigana): the stored paragraph text counts the annotation and the base text, so the model counts both
          // as one block that no edit may cut. The text around it can be edited.
          if (parts.some(el => name(el) !== 'ruby' && name(el) !== 't') || parts.some(el => name(el) === 't')) unsupported('a run holds ruby text together with other content; edit the other runs', RUBY_REMEDY);
          const hidden = parts.map(visibleText).join('');
          if (hidden) {
            opaque.push({kind:'ruby', start:text.length, end:text.length + hidden.length, elements:[child]});
            text += hidden;
          }
          continue;
        }
        const unknown = parts.find(el => name(el) !== 't' && !safeAtoms.has(name(el)));
        if (unknown) unsupported(`a run contains an element that the editor does not model (w:${name(unknown)})`);
        const content = runText(child);
        for (const part of parts) if (name(part) === 'sym') {
          const character = characterOf(part);
          if (character !== null) symbols.set(character, part);
        }
        // A text box or drawing keeps its text in w:t elements below the run. The stored paragraph text
        // counts them, so the model counts them too, as one block that no edit may cut. When skipTextBoxes
        // is set (find/replace), text boxes are treated as opaque anchors and edited as their own paragraphs.
        if (skipTextBoxes && parts.some(hasTextBox)) {
          if (content) unsupported('a run holds both text and a text box or drawing with text; edit the other runs');
          anchors.push({element:child, at:text.length, opens:false, object:true, picture:parts.some(el => PICTURES.has(name(el)))});
          continue;
        }
        const hidden = parts.filter(el => characterOf(el) === null).map(visibleText).join('');
        if (hidden) {
          if (content) unsupported('a run holds both text and a text box or drawing with text; edit the other runs');
          opaque.push({kind:'object', start:text.length, end:text.length + hidden.length, elements:[child]});
          text += hidden;
          continue;
        }
        if (content) segments.push({run:child, start:text.length, end:text.length + content.length});
        else if (parts.some(isObjectPart)) anchors.push({element:child, at:text.length, opens:false, object:true, picture:parts.some(el => PICTURES.has(name(el)))});
        text += content;
      } else if (tag === 'sdt' && isEditableTextControl(child)) {
        // A plain text control holds runs of text, like a link: its text can be edited, and a run that an edit splits stays inside it.
        visit(kids(child).find(el => name(el) === 'sdtContent')!);
      } else if (tag === 'fldSimple' || tag === 'sdt') {
        const value = visibleText(child);
        opaque.push({kind:tag === 'sdt' ? 'sdt' : 'field', start:text.length, end:text.length + value.length, elements:[child]});
        text += value;
      } else if (child.namespaceURI === 'http://schemas.openxmlformats.org/officeDocument/2006/math' && (tag === 'oMath' || tag === 'oMathPara')) {
        // A display equation is not part of the paragraph's text; an inline one reads as \(latex\).
        const latex = tag === 'oMathPara' ? '' : ommlToLatex(child) ?? Array.from(child.getElementsByTagName('m:t')).map(t => t.textContent || '').join('');
        const value = tag === 'oMathPara' ? '' : `\\(${latex}\\)`;
        opaque.push({kind:'math', start:text.length, end:text.length + value.length, elements:[child]});
        text += value;
      } else if (tag === 'hyperlink' || tag === 'smartTag' || tag === 'ins' || tag === 'bdo' || tag === 'dir' || tag === 'customXml') {
        // Wrappers that hold ordinary runs. A run that an edit splits stays inside its wrapper, because the split
        // inserts the new run into the run's own parent.
        visit(child);
      } else if (tag === 'AlternateContent') {
        if (skipTextBoxes && hasTextBox(child)) {
          anchors.push({element:child, at:text.length, opens:false, object:true, picture:true});
          continue;
        }
        const hidden = visibleText(child);
        if (hidden) {
          opaque.push({kind:'object', start:text.length, end:text.length + hidden.length, elements:[child]});
          text += hidden;
        }
      } else if (tag === 'moveFrom' || tag === 'moveTo' || tag.startsWith('moveFromRange') || tag.startsWith('moveToRange')) {
        unsupported(PARTIAL_MOVE, null);
      } else if (tag === 'pPr' || tag === 'proofErr' || tag === 'del') {
        // A deletion adds nothing to the text, whatever it holds.
        continue;
      } else if (tag.startsWith('bookmark') || tag.startsWith('commentRange') || tag === 'permStart' || tag === 'permEnd') {
        anchors.push({element:child, at:text.length, opens:tag.endsWith('Start'), object:false});
      } else {
        unsupported(`unsupported ${child.tagName} structure`);
      }
    }
  }
  visit(paragraph);
  if (field) unsupported(FIELD_SPAN, null);
  // A paragraph whose only words are in its equations is listed without them.
  if (expectedText !== undefined && text !== expectedText && withoutMath(text, opaque) !== expectedText) unsupported('the paragraph text and text map differ');
  return {paragraph, segments, opaque, text, anchors, symbols, ...(skipTextBoxes ? {skipTextBoxes} : {})};
}

const WORDS = new Intl.Segmenter('und', { granularity: 'word' });
const MARK = /[\p{P}\p{S}\t\n\f\v­]/u;

/** Places where a difference may start or end inside `text`: between words, and beside any punctuation. */
function boundaries(text: string): Set<number> {
  const out = new Set<number>([0, text.length]);
  for (const piece of WORDS.segment(text)) out.add(piece.index);
  for (let i = 1; i < text.length; i++) if (MARK.test(text[i - 1]) || MARK.test(text[i])) out.add(i);
  return out;
}

/**
 * Narrows each deleted and inserted pair to what really differs, so punctuation and neighbouring runs keep their
 * own formatting. A cut may fall between words, beside punctuation, or where one run of the paragraph ends.
 */
function narrow(chunks: DiffChunk[], runEnds: ReadonlySet<number>): DiffChunk[] {
  const out: DiffChunk[] = [];
  const push = (type: DiffChunk['type'], text: string): void => {
    if (!text) return;
    if (out.length && out[out.length - 1].type === type) out[out.length - 1].text += text;
    else out.push({type, text});
  };
  let at = 0;
  for (let i = 0; i < chunks.length; i++) {
    const first = chunks[i];
    const second = chunks[i + 1];
    if (first.type === 'equal' || !second || second.type === 'equal' || second.type === first.type) {
      push(first.type, first.text);
      if (first.type !== 'insert') at += first.text.length;
      continue;
    }
    const removed = first.type === 'delete' ? first.text : second.text;
    const added = first.type === 'delete' ? second.text : first.text;
    const inRemoved = boundaries(removed);
    const inAdded = boundaries(added);
    const fits = (r: number, a: number): boolean => (inRemoved.has(r) && inAdded.has(a)) || runEnds.has(at + r);
    let same = 0;
    while (same < removed.length && same < added.length && removed[same] === added[same]) same++;
    while (same > 0 && !fits(same, same)) same--;
    let tail = 0;
    const room = Math.min(removed.length, added.length) - same;
    while (tail < room && removed[removed.length - 1 - tail] === added[added.length - 1 - tail]) tail++;
    while (tail > 0 && !fits(removed.length - tail, added.length - tail)) tail--;
    push('equal', removed.slice(0, same));
    push('delete', removed.slice(same, removed.length - tail));
    push('insert', added.slice(same, added.length - tail));
    push('equal', removed.slice(removed.length - tail));
    at += removed.length;
    i++;
  }
  return out;
}

/** The places in the paragraph text where one run ends and another begins. */
export function runBoundaries(model: RunModel): Set<number> {
  return new Set([...model.segments, ...model.opaque].flatMap(part => [part.start, part.end]));
}

/** Trim identical whole tokens before the existing bounded word diff, then narrow each difference. */
export function diffForEdit(oldText: string, newText: string, runEnds: ReadonlySet<number> = new Set()): DiffChunk[] {
  const oldTokens = oldText.split(/(\s+)/);
  const newTokens = normalizeLineEnds(newText).split(/(\s+)/);
  let prefix = 0;
  while (prefix < oldTokens.length && prefix < newTokens.length && oldTokens[prefix] === newTokens[prefix]) prefix++;
  let oldEnd = oldTokens.length;
  let newEnd = newTokens.length;
  while (oldEnd > prefix && newEnd > prefix && oldTokens[oldEnd - 1] === newTokens[newEnd - 1]) { oldEnd--; newEnd--; }
  const oldMiddle = oldTokens.slice(prefix, oldEnd).join('');
  const newMiddle = newTokens.slice(prefix, newEnd).join('');
  if (oldMiddle.split(/(\s+)/).length * newMiddle.split(/(\s+)/).length > 2_500_000) unsupported('the changed span is too large; split the edit');
  const result: DiffChunk[] = [];
  const left = oldTokens.slice(0, prefix).join('');
  const right = oldTokens.slice(oldEnd).join('');
  if (left) result.push({type:'equal', text:left});
  result.push(...wordDiff(oldMiddle, newMiddle));
  if (right) result.push({type:'equal', text:right});
  return narrow(result, runEnds);
}

function setText(run: Element, text: string): void {
  for (const child of kids(run)) if (name(child) !== 'rPr') run.removeChild(child);
  appendRunText(run, text);
}

/** Split mixed text/object runs at child boundaries while retaining each atom. */
function separateMixedRuns(model: RunModel, changes: readonly {type: DiffChunk['type']; text: string; at: number}[], nextId: () => number): void {
  for (const segment of [...model.segments]) {
    const run = segment.run;
    const parts = kids(run).filter(el => name(el) !== 'rPr');
    if (parts.length < 2 || !parts.some(el => name(el) !== 't')) continue;
    const touched = changes.some(chunk => chunk.type === 'insert'
      ? chunk.at >= segment.start && chunk.at <= segment.end
      : chunk.type === 'delete' && chunk.at < segment.end && chunk.at + chunk.text.length > segment.start);
    if (!touched) continue;
    const parent = run.parentNode;
    if (!parent) continue;
    const properties = kids(run).find(el => name(el) === 'rPr');
    for (const [index, child] of parts.entries()) {
      const next = run.cloneNode(false) as Element;
      if (properties) next.appendChild(index === 0 ? properties.cloneNode(true) : copyProperties(properties, nextId));
      next.appendChild(child);
      parent.insertBefore(next, run);
    }
    parent.removeChild(run);
  }
  const refreshed = buildRunModel(model.paragraph, model.text, { skipTextBoxes: model.skipTextBoxes });
  model.segments = refreshed.segments;
  model.opaque = refreshed.opaque;
  model.anchors = refreshed.anchors;
}

function splitAt(segments: Segment[], offset: number, nextId: () => number): void {
  const i = segments.findIndex(segment => segment.start < offset && offset < segment.end);
  if (i < 0) return;
  const segment = segments[i];
  const current = runText(segment.run);
  const index = offset - segment.start;
  const clone = segment.run.cloneNode(true) as Element;
  const cloneProps = kids(clone).find(el => name(el) === 'rPr');
  if (cloneProps) clone.replaceChild(copyProperties(cloneProps, nextId), cloneProps);
  setText(segment.run, current.slice(0, index));
  setText(clone, current.slice(index));
  segment.run.parentNode!.insertBefore(clone, segment.run.nextSibling);
  segments.splice(i + 1, 0, {run:clone, start:offset, end:segment.end});
  segment.end = offset;
}

function stamp(element: Element, options: RunEditOptions, id: number): void {
  stampRevision(element, id, options.author, options.date);
}

/**
 * A simple field (`w:fldSimple`) can be converted to a complex field (begin, instruction, separate, result, end) when its
 * result is plain runs. Only then can a tracked deletion be written for it: `w:fldSimple` may not sit inside `w:del`, and a
 * `w:del` inside it would delete the cached result only and leave the field behind.
 */
function simpleFieldCanBeConverted(field: Element): boolean {
  if (!field.getAttributeNS(WORD_NS, 'instr') && !field.getAttribute('w:instr')) return false;
  return kids(field).every(child => name(child) === 'r' &&
    kids(child).every(el => name(el) === 'rPr' || name(el) === 't' || SAFE_ATOMS.has(name(el))));
}

/**
 * Replaces a simple field with the same field written as a complex field and returns the new runs in order. The result
 * runs move over unchanged, so the text, its formatting and the text coordinates stay the same. The marker runs copy the
 * formatting of the first result run (without a tracked formatting change, which belongs to that run only). `w:fldLock`
 * and `w:dirty` move to the begin marker, where a complex field keeps them.
 */
function expandSimpleField(field: Element): Element[] {
  const doc = field.ownerDocument!;
  const parent = field.parentNode!;
  const results = kids(field);
  const properties = results.map(run => kids(run).find(el => name(el) === 'rPr')).find(Boolean);
  const markerRun = (fill: (run: Element) => void): Element => {
    const run = createWordElement(doc, 'w:r');
    if (properties) run.appendChild(propertiesForNewText(properties));
    fill(run);
    return run;
  };
  const fieldChar = (type: 'begin' | 'separate' | 'end'): Element => markerRun(run => {
    const mark = createWordElement(doc, 'w:fldChar');
    mark.setAttributeNS(WORD_NS, 'w:fldCharType', type);
    if (type === 'begin') {
      for (const attribute of ['fldLock', 'dirty']) {
        const value = field.getAttributeNS(WORD_NS, attribute) ?? field.getAttribute(`w:${attribute}`);
        if (value) mark.setAttributeNS(WORD_NS, `w:${attribute}`, value);
      }
    }
    run.appendChild(mark);
  });
  const instruction = markerRun(run => {
    const text = createWordElement(doc, 'w:instrText');
    text.setAttribute('xml:space', 'preserve');
    text.appendChild(doc.createTextNode(field.getAttributeNS(WORD_NS, 'instr') || field.getAttribute('w:instr') || ''));
    run.appendChild(text);
  });
  const expanded = [fieldChar('begin'), instruction, fieldChar('separate'), ...results, fieldChar('end')];
  for (const run of expanded) parent.insertBefore(run, field);
  parent.removeChild(field);
  return expanded;
}

/** True when the text can go into one w:t as it is: no character that needs its own element, none XML cannot hold. */
function isPlainText(value: string): boolean {
  return Array.from(value).every(c => c >= ' ' && c !== NO_BREAK_HYPHEN && c !== SOFT_HYPHEN && c !== '\ufffe' && c !== '\uffff');
}

/** The field type, such as PAGEREF, from its instruction. */
function fieldType(elements: Element[]): string {
  const instruction = elements.map(el => name(el) === 'fldSimple'
    ? el.getAttributeNS(WORD_NS, 'instr') || el.getAttribute('w:instr') || ''
    : Array.from(el.getElementsByTagName('w:instrText')).map(part => part.textContent ?? '').join('')).join('');
  return instruction.trim().split(/\s+/)[0].toUpperCase();
}

function refuseFieldEdit(model: RunModel, field: Opaque, removed: boolean): never {
  const shown = model.text.slice(field.start, field.end);
  const reads = shown ? `shown as ${JSON.stringify(shown.length > 60 ? `${shown.slice(0, 60)}...` : shown)}` : 'which shows no text';
  unsupported(`the edit would ${removed ? 'remove' : 'change'} the ${fieldType(field.elements)} field, ${reads}`, FIELD_EDIT_REMEDY);
}

/** Part of a field cannot be kept, so a change that reaches into one is widened to take in all of its text. */
function widenToFields(chunks: DiffChunk[], model: RunModel): DiffChunk[] {
  // The differences as spans of the old text with what takes their place.
  let changes: { from: number; to: number; text: string }[] = [];
  let at = 0;
  for (const chunk of chunks) {
    if (chunk.type === 'equal') { at += chunk.text.length; continue; }
    let last = changes[changes.length - 1];
    if (!last || last.to !== at) changes.push(last = { from: at, to: at, text: '' });
    if (chunk.type === 'insert') last.text += chunk.text;
    else last.to = at += chunk.text.length;
  }
  for (const field of model.opaque.filter(item => item.kind === 'field' && item.end > item.start)) {
    const reaching = changes.filter(change => change.from < field.end && change.to > field.start);
    if (!reaching.length) continue;
    const from = Math.min(field.start, reaching[0].from);
    const to = Math.max(field.end, reaching[reaching.length - 1].to);
    let text = '';
    let copied = from;
    for (const change of reaching) {
      text += model.text.slice(copied, change.from) + change.text;
      copied = change.to;
    }
    text += model.text.slice(copied, to);
    changes = [...changes.filter(change => !reaching.includes(change)), { from, to, text }].sort((a, b) => a.from - b.from);
  }
  const out: DiffChunk[] = [];
  let done = 0;
  const push = (type: DiffChunk['type'], text: string): void => { if (text) out.push({ type, text }); };
  for (const change of changes) {
    push('equal', model.text.slice(done, change.from));
    push('delete', model.text.slice(change.from, change.to));
    push('insert', change.text);
    done = change.to;
  }
  push('equal', model.text.slice(done));
  return out;
}

/** Everything that can refuse an edit. Nothing in the document changes. */
function checkChunks(model: RunModel, requested: DiffChunk[], options: RunEditOptions) {
  const chunks = options.fields === 'replace' ? widenToFields(requested, model) : requested;
  const expected = chunks.filter(chunk => chunk.type !== 'insert').map(chunk => chunk.text).join('');
  if (expected !== model.text) unsupported('the requested text spans do not match the paragraph');
  const positions: {type: DiffChunk['type']; text: string; at: number}[] = [];
  let position = 0;
  for (const chunk of chunks) {
    positions.push({...chunk, at:position});
    if (chunk.type !== 'insert') position += chunk.text.length;
  }
  for (const chunk of positions) {
    if (chunk.type !== 'equal') for (let i = 0; i < chunk.text.length; i++) {
      const code = chunk.text.charCodeAt(i);
      if (code >= 0xD800 && code <= 0xDBFF) {
        const next = chunk.text.charCodeAt(++i);
        if (!(next >= 0xDC00 && next <= 0xDFFF)) unsupported('the changed text contains an unpaired Unicode surrogate');
      } else if (code >= 0xDC00 && code <= 0xDFFF) unsupported('the changed text contains an unpaired Unicode surrogate');
    }
    const end = chunk.at + (chunk.type === 'insert' ? 0 : chunk.text.length);
    for (const at of [chunk.at, end]) {
      if (at > 0 && at < model.text.length && /[\uD800-\uDBFF]/.test(model.text[at - 1]) && /[\uDC00-\uDFFF]/.test(model.text[at])) unsupported('an edit would split a Unicode surrogate pair');
    }
  }
  // Simple fields that a tracked deletion covers whole. They are converted after every check has passed, so a refusal
  // leaves the paragraph as it was.
  const toConvert: Opaque[] = [];
  for (const chunk of positions) {
    if (chunk.type === 'equal') continue;
    const end = chunk.at + (chunk.type === 'delete' ? chunk.text.length : 0);
    for (const item of model.opaque) {
      const cuts = chunk.type === 'insert'
        ? chunk.at > item.start && chunk.at < item.end
        : chunk.at < item.end && end > item.start;
      const emptyField = chunk.type === 'delete' && options.includeEmptyFields && item.kind === 'field' &&
        item.start === item.end && chunk.at <= item.start && end >= item.end;
      if (!cuts && !emptyField) continue;
      if (item.kind === 'object') {
        const covered = chunk.type === 'delete' && chunk.at <= item.start && end >= item.end;
        if (covered && options.allowObjectDelete) continue;
        unsupported('the changed span would cut or remove a text box or drawing that contains text; edit the text outside it');
      }
      if (item.kind === 'ruby') unsupported('the changed span would cut or remove ruby text (furigana)', RUBY_REMEDY);
      const wholeField = chunk.type === 'delete' && item.kind === 'field' && chunk.at <= item.start && end >= item.end;
      if (item.kind === 'field' && !options.fields) refuseFieldEdit(model, item, wholeField);
      if (!wholeField) {
        if (item.kind === 'math') unsupported(`paragraph contains math in the changed span: the equation ${model.text.slice(item.start, item.end) || 'shown on its own line'} cannot be changed as text`, INLINE_OBJECT_REMEDY);
        if (item.kind === 'sdt') unsupported('the changed span cuts through sdt', INLINE_OBJECT_REMEDY);
        unsupported(`the changed span cuts through ${item.kind}`, FIELD_CUT_REMEDY);
      }
      const simple = options.tracked ? item.elements.find(el => name(el) === 'fldSimple') : undefined;
      if (simple) {
        if (!simpleFieldCanBeConverted(simple))
          unsupported('a tracked deletion of a simple field needs the field result to be plain runs, and this one holds a link, a tracked change or another wrapper', SIMPLE_FIELD_REMEDY);
        if (!toConvert.includes(item)) toConvert.push(item);
      }
    }
  }
  return { positions, toConvert };
}

/** Apply a prepared edit after verifying its old-text coordinates. */
export function applyChunks(model: RunModel, chunks: DiffChunk[], options: RunEditOptions): number[] {
  const controls = placeholderControlsOf(model.paragraph);
  const ids = applyChunksRaw(model, chunks, options);
  // A control whose placeholder was replaced has a value now, as when a person types into it in Word.
  settleFilledControls(controls);
  return options.tracked && ids.length ? settleNestedRevisions(model.paragraph, options.author, ids, options.nextId, options.date) : ids;
}

/**
 * The placeholders of the paragraph that are still prompts after the edit. A placeholder is all the neighbouring runs in a
 * placeholder style. It is filled when the caller asked for all of it to be replaced, when a bracketed one loses a bracket,
 * or when no word of it stays.
 */
function promptsLeft(model: RunModel, positions: readonly { type: DiffChunk['type']; text: string; at: number }[], asked: RunEditOptions['asked']): { start: number; end: number }[] {
  const spans: { start: number; end: number }[] = [];
  for (const segment of model.segments) {
    if (!hasPlaceholderStyle(propertiesOf(segment.run))) continue;
    const last = spans[spans.length - 1];
    if (last && last.end === segment.start) last.end = segment.end;
    else spans.push({ start: segment.start, end: segment.end });
  }
  const removed = (at: number): boolean => positions.some(chunk => chunk.type === 'delete' && chunk.at <= at && at < chunk.at + chunk.text.length);
  return spans.filter(span => {
    if (asked?.some(piece => piece.start <= span.start && piece.end >= span.end)) return false;
    if (/^\[[^\]]*\]$/.test(model.text.slice(span.start, span.end)) && (removed(span.start) || removed(span.end - 1))) return false;
    return positions.some(chunk => chunk.type === 'equal' &&
      /[\p{L}\p{N}]/u.test(chunk.text.slice(Math.max(0, span.start - chunk.at), Math.max(0, span.end - chunk.at))));
  });
}

function applyChunksRaw(model: RunModel, chunks: DiffChunk[], options: RunEditOptions): number[] {
  const { positions, toConvert } = checkChunks(model, chunks, options);
  if (!positions.some(chunk => chunk.type !== 'equal' && (chunk.text.length || (chunk.type === 'delete' && options.includeEmptyFields && model.opaque.some(item => item.kind === 'field' && item.start === item.end))))) return [];
  for (const item of toConvert) item.elements = expandSimpleField(item.elements.find(el => name(el) === 'fldSimple')!);
  const prompts = promptsLeft(model, positions, options.asked);
  // A paragraph whose visible text is entirely in one plain text run can be
  // edited in place. This keeps its surrounding anchors and existing run
  // structure without fragmenting a replacement into separate word runs.
  if (!options.tracked && !options.plain && model.segments.length === 1 && model.opaque.length === 0 && !model.anchors.some(anchor => anchor.object)) {
    const run = model.segments[0].run;
    const contents = kids(run).filter(el => name(el) !== 'rPr');
    const value = chunks.filter(chunk => chunk.type !== 'delete').map(chunk => chunk.text).join('');
    if (contents.length === 1 && name(contents[0]) === 't' && isPlainText(value)) {
      contents[0].textContent = value;
      const properties = propertiesOf(run);
      if (properties && !prompts.length) dropPlaceholderStyle(properties);
      if (/^\s|\s$/.test(value)) contents[0].setAttribute('xml:space', 'preserve');
      else contents[0].removeAttribute('xml:space');
      return [];
    }
  }
  const fieldInDelete = (item: Opaque, start: number, end: number): boolean =>
    item.kind === 'object' ? item.start >= start && item.end <= end :
    item.kind === 'field' && item.start >= start && item.end <= end &&
    (item.start !== item.end || options.includeEmptyFields === true || (item.start > start && item.end < end));
  // Reserve ids in document order before changing the tree. Applying spans
  // right to left must not make their public ids run backwards.
  const planned = new Map<typeof positions[number], number[]>();
  const ids: number[] = [];
  if (options.tracked) {
    for (const chunk of positions) {
      if (chunk.type === 'equal' || (!chunk.text.length && !(chunk.type === 'delete' && options.includeEmptyFields))) continue;
      const end = chunk.at + (chunk.type === 'delete' ? chunk.text.length : 0);
      const textCount = model.segments.reduce((total, segment) => {
        const parts = kids(segment.run).filter(el => name(el) !== 'rPr');
        if (parts.length < 2 || !parts.some(el => name(el) !== 't')) return total + Number(segment.start < end && segment.end > chunk.at);
        let offset = segment.start;
        for (const part of parts) {
          const next = offset + (characterOf(part)?.length ?? 0);
          if (next > offset && offset < end && next > chunk.at) total++;
          offset = next;
        }
        return total;
      }, 0);
      const count = chunk.type === 'insert' ? 1 :
        textCount +
        model.opaque.filter(o => fieldInDelete(o, chunk.at, end))
          .reduce((sum, o) => sum + o.elements.length, 0);
      const reserved = Array.from({length:count}, () => options.nextId());
      planned.set(chunk, reserved);
      ids.push(...reserved);
    }
  }
  separateMixedRuns(model, positions, options.nextId);
  const segments = model.segments;
  type Positioned = typeof positions[number];
  // A deletion and the insertion beside it are one replacement, which starts where the deletion starts.
  const edits: {at: number; end: number; remove?: Positioned; add?: Positioned}[] = [];
  let open: typeof edits[number] | null = null;
  for (const chunk of positions) {
    if (chunk.type === 'equal') { open = null; continue; }
    if (!open) edits.push(open = {at:chunk.at, end:chunk.at});
    if (chunk.type === 'delete') { open.remove = chunk; open.end = chunk.at + chunk.text.length; }
    else open.add = chunk;
  }
  const doc = model.paragraph.ownerDocument!;

  const insert = (edit: typeof edits[number], chunk: Positioned, id: number | undefined): void => {
    const first = segments.find(s => s.start === edit.at && s.end > s.start);
    const previous = segments.find(s => s.end === edit.at && s.end > s.start);
    // Replacing text keeps the formatting of the first character replaced; adding text keeps that of the one before.
    const ref = edit.remove ? first ?? previous : previous ?? first;
    const run = createWordElement(doc, 'w:r');
    const properties = options.plain ? null : ref ? propertiesOf(ref.run) : segments.length === 0 ? markProperties(model.paragraph) : null;
    const stillPrompt = prompts.some(prompt => edit.remove
      ? edit.at < prompt.end && edit.end > prompt.start
      : edit.at > prompt.start && edit.at < prompt.end);
    if (properties) run.appendChild(propertiesForNewText(properties, stillPrompt));
    appendRunText(run, chunk.text, model.symbols);
    let inserted: Element = run;
    if (options.tracked) {
      const wrapper = createWordElement(doc, 'w:ins');
      stamp(wrapper, options, id!);
      wrapper.appendChild(run); inserted = wrapper;
    }
    const anchorOf = (r: Element): Element => (r.parentNode && name(r.parentNode as Element) === 'del' ? r.parentNode as Element : r);
    const before = (el: Element): void => { el.parentNode!.insertBefore(inserted, el); };
    const after = (el: Element): void => { el.parentNode!.insertBefore(inserted, el.nextSibling); };

    // Where the new text goes: after what was replaced, but before anything that sat inside it.
    const inside = edit.remove ? model.anchors.filter(a => a.at > edit.at && a.at <= edit.end) : [];
    const stop = inside.length ? Math.min(...inside.map(a => a.at)) : edit.end;
    if (inside.some(a => a.object && a.at < edit.end)) {
      options.notes?.push('A picture or note mark sat inside the replaced text; it now follows the new text.');
    }
    const fieldAtEnd = model.opaque.find(item => item.end === stop && item.elements[item.elements.length - 1]?.parentNode);
    const fieldAtStart = model.opaque.find(item => item.start === stop && item.elements[0]?.parentNode);
    // Text added at one place goes after the pictures, marks and range ends there, so a note mark stays with its
    // word, and before a range that opens there. A picture that ends the paragraph stays at the end.
    const ending = edit.at === model.text.length && edit.at > 0;
    const here = edit.remove ? [] : model.anchors.filter(a => a.at === edit.at && a.element.parentNode && !(a.picture && ending));
    if (here.length) {
      const opening = here.find(a => a.opens);
      if (opening) before(opening.element);
      else after(here[here.length - 1].element);
    } else if (fieldAtEnd) after(fieldAtEnd.elements[fieldAtEnd.elements.length - 1]);
    else if (fieldAtStart) before(fieldAtStart.elements[0]);
    else if (edit.remove) {
      const last = [...segments].reverse().find(s => s.end === stop && s.end > s.start && s.start >= edit.at);
      // Text that began outside a link or other wrapper is not moved into it.
      if (last && (!first || last.run.parentNode === first.run.parentNode)) after(anchorOf(last.run));
      else if (first) before(anchorOf(first.run));
      else model.paragraph.appendChild(inserted);
    } else if (previous && previous.run.parentNode) after(anchorOf(previous.run));
    else if (first && first.run.parentNode) before(anchorOf(first.run));
    else model.paragraph.appendChild(inserted);
  };

  const remove = (chunk: Positioned, reserved: number[]): number => {
    let used = 0;
    const end = chunk.at + chunk.text.length;
    const fieldElements = model.opaque
      .filter(value => fieldInDelete(value, chunk.at, end))
      .flatMap(value => value.elements.map(element => ({element, field:value.kind === 'field'})));
    const textElements = segments
      .filter(s => s.start >= chunk.at && s.end <= end && s.end > s.start)
      .map(s => ({element:s.run, field:false}));
    const isObject = new Set(model.opaque.filter(value => value.kind === 'object').flatMap(value => value.elements));
    const order = new Map(Array.from(model.paragraph.getElementsByTagName('*')).map((el, i) => [el, i]));
    const targets = [...fieldElements, ...textElements].sort((a,b) =>
      (order.get(a.element) ?? -1) - (order.get(b.element) ?? -1)
    );
    for (const target of targets) {
      const element = target.element;
      const parent = element.parentNode;
      if (!parent) continue;
      if (options.tracked) {
        const wrapper = createWordElement(doc, 'w:del');
        stamp(wrapper, options, reserved[used++]);
        parent.insertBefore(wrapper, element);
        wrapper.appendChild(element);
        if (target.field) {
          for (const [from, to] of [['w:t', 'w:delText'], ['w:instrText', 'w:delInstrText']]) {
            for (const source of Array.from(element.getElementsByTagName(from))) {
              const replacement = createWordElement(doc, to);
              for (const attr of Array.from(source.attributes)) replacement.setAttributeNS(attr.namespaceURI, attr.name, attr.value);
              while (source.firstChild) replacement.appendChild(source.firstChild);
              source.parentNode!.replaceChild(replacement, source);
            }
          }
        } else if (!isObject.has(element)) markRunDeleted(element);
      } else parent.removeChild(element);
    }
    return used;
  };

  for (const edit of edits.reverse()) {
    splitAt(segments, edit.at, options.nextId);
    splitAt(segments, edit.end, options.nextId);
    // The insertion is placed first, while the runs it replaces are still there to place it by.
    if (edit.add && edit.add.text) {
      const reserved = planned.get(edit.add) ?? [];
      insert(edit, edit.add, reserved[0]);
      if (options.tracked && reserved.length !== 1) throw new Error('Internal revision allocation mismatch');
    }
    if (edit.remove) {
      const reserved = planned.get(edit.remove) ?? [];
      const used = remove(edit.remove, reserved);
      if (options.tracked && used !== reserved.length) throw new Error('Internal revision allocation mismatch');
    }
  }
  return ids;
}

/**
 * Gives a paragraph the new text, changing only what differs. With `plain`, all of the text is written anew without
 * run formatting. `expectedText` is the text the caller read, when the document may have moved on since.
 */
export function writeParagraphText(paragraph: Element, text: string, options: RunEditOptions, expectedText?: string): number[] {
  const { model, chunks } = planParagraphText(paragraph, text, options, expectedText);
  return applyChunks(model, chunks, options);
}

function planParagraphText(paragraph: Element, text: string, options: RunEditOptions, expectedText?: string) {
  refuseClosedControl(paragraph);
  const model = buildRunModel(paragraph, expectedText);
  const wanted = normalizeLineEnds(text);
  const chunks: DiffChunk[] = options.plain
    ? [{type:'delete' as const, text:model.text}, {type:'insert' as const, text:wanted}].filter(chunk => chunk.text)
    : diffForEdit(model.text, wanted, runBoundaries(model));
  return { model, chunks };
}

/**
 * Makes the changes of a replaced phrase read as one replacement: text the old and the new phrase share counts only when it holds a
 * character other than a space. "John Smith" to "Jane Doe" is one change, not two words changed around a kept space; "Net 30 days" to
 * "Net 45 days" still changes only "30". The deletions of a change come before its insertions.
 */
function joinWordChanges(chunks: readonly DiffChunk[]): DiffChunk[] {
  const out: DiffChunk[] = [];
  let removed = '';
  let added = '';
  const flush = (): void => {
    if (removed) out.push({ type: 'delete', text: removed });
    if (added) out.push({ type: 'insert', text: added });
    removed = added = '';
  };
  for (let i = 0; i < chunks.length; i++) {
    const chunk = chunks[i];
    if (!chunk.text) continue;
    // A space between two changes belongs to the change.
    const next = chunks.slice(i + 1).find(c => c.text);
    if (chunk.type === 'equal' && !/\S/.test(chunk.text) && (removed || added) && next && next.type !== 'equal') { removed += chunk.text; added += chunk.text; continue; }
    if (chunk.type === 'delete') removed += chunk.text;
    else if (chunk.type === 'insert') added += chunk.text;
    else { flush(); out.push({ ...chunk }); }
  }
  flush();
  return out;
}

/** One piece of a paragraph's visible text and what replaces it. `start` and `end` count characters of the visible text. */
export interface TextSpan { start: number; end: number; text: string }

/**
 * Replaces the given pieces of a paragraph's visible text and leaves the rest as it is. Inside a piece, the old text is compared with the
 * new text as a whole-paragraph edit does, so only the characters that change are rewritten: text that stays keeps its runs (a bold word
 * stays bold, a field or a link the piece spans stays whole), a changed character takes the formatting of the one it replaces, and a
 * tracked edit marks only the changed characters. The pieces must be in order and must not overlap.
 */
export function replaceTextSpans(paragraph: Element, spans: readonly TextSpan[], options: RunEditOptions, expectedText?: string): number[] {
  refuseClosedControl(paragraph);
  const model = buildRunModel(paragraph, expectedText, { skipTextBoxes: options.skipTextBoxes });
  const boundaries = runBoundaries(model);
  const chunks: DiffChunk[] = [];
  const push = (chunk: DiffChunk): void => {
    const last = chunks[chunks.length - 1];
    if (last && last.type === chunk.type) last.text += chunk.text;
    else chunks.push({ ...chunk });
  };
  let at = 0;
  for (const span of spans) {
    if (span.start < at || span.end < span.start || span.end > model.text.length) unsupported('the replaced pieces overlap or lie outside the paragraph');
    if (span.start > at) push({ type: 'equal', text: model.text.slice(at, span.start) });
    const before = model.text.slice(span.start, span.end);
    const after = normalizeLineEnds(span.text);
    if (options.plain) {
      if (before) push({ type: 'delete', text: before });
      if (after) push({ type: 'insert', text: after });
    } else {
      // Run boundaries inside the piece, counted from its start, so the comparison cuts where the formatting changes.
      const local = new Set([...boundaries].filter(b => b > span.start && b < span.end).map(b => b - span.start));
      for (const chunk of joinWordChanges(diffForEdit(before, after, local))) push(chunk);
    }
    at = span.end;
  }
  if (at < model.text.length) push({ type: 'equal', text: model.text.slice(at) });
  return applyChunks(model, chunks, { ...options, asked: spans });
}

/** Gives a table cell the new text: it goes in the cell's first paragraph, and the text of the others is removed. */
export function writeCellText(cell: Element, text: string, options: RunEditOptions): number[] {
  const paragraphs = cellParagraphs(cell);
  if (paragraphs.length === 0) {
    const created = createWordElement(cell.ownerDocument!, 'w:p');
    cell.appendChild(created);
    paragraphs.push(created);
  }
  if (!options.plain && paragraphs.map(visibleText).join('') === normalizeLineEnds(text)) return [];
  // Every paragraph is checked before any is changed, so a refusal leaves the cell as it was.
  const plans = paragraphs.map((paragraph, index) => planParagraphText(paragraph, index === 0 ? text : '', options));
  for (const { model, chunks } of plans) checkChunks(model, chunks, options);
  return plans.flatMap(({ model, chunks }) => applyChunks(model, chunks, options));
}
