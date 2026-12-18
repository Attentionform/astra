import { createWordElement, createMathElement } from '../ooxml/ns';
import { takeRevisionId } from '../ooxml/revision-ids';
import { trackDeletedContent, trackDeletedRuns, trackInsertedRuns } from '../ooxml/tracked-marks';
import { isDeletedMath, textWithMath } from '../ooxml/math-text';
import { ommlToLatex } from '../ooxml/omml';
import { revisionStampOf, trackingRequested } from '../tracking-policy';
import { toError } from '../errors';
import { latexToOmmlElement } from '../ooxml/omml';
import { DocumentAST, Node, Section, calculateNodeChecksumSync } from '../ast';
import { appendPoint, rememberAfter } from './after-point';
import { BaseOperation } from './base';
import { XMLSerializer } from '@xmldom/xmldom';
import { DOMParser } from '../ooxml/dom-parser';
import * as crypto from 'crypto';
import { sanitizeXml } from '../validator';
import { DocxParser } from '../parser';
import { insertIntoSection } from '../parser/sections';
import { resolveReproducibleMode } from '../zip-hardening';
import { assertNoXxe } from '../ooxml/xxe-guard';
import { buildEquationTable, isEquationTable, assertNewLabel, type EquationNumber } from './equation-table';
import { bookmarkNameOf } from './numbering';
import { readNumberingSettings } from './numbering-settings';
import { textWidthTwipsOf } from './chart-size';
import { stampMissingParaIds } from './insert';

/**
 * Insert or replace an equation as native Word math (`action: 'equation'`). `latex` holds the equation and `mode` says how to read it.
 */
export interface EquationOperation extends BaseOperation {
  action: 'equation';
  operation: 'insert' | 'replace';
  anchor?: string;
  position?: 'before' | 'after';
  target?: string;
  /** replace: the LaTeX of the formula to change, as inspect shows it, when the paragraph holds more than one. */
  find?: string;
  /**
   * The equation, as a subset of LaTeX or as plain math text. LaTeX is converted to a Word equation. Supported: fractions, binomials, roots, subscripts and
   * superscripts, sums and integrals, brackets and norms, matrices, `cases`, `aligned`, braces and lines over and under, the math alphabets (`\mathbb`, `\mathcal`,
   * `\mathfrak`), bold, upright and typewriter letters, symbols and named functions. Text without a backslash is stored as written. A construct that is not supported
   * throws `E_VALIDATION`.
   */
  latex: string;
  /**
   * `auto` (default): LaTeX containing a backslash, `^` or `_` becomes a real
   * equation, anything else stays literal text. `latex`: always convert.
   * `plain`: keep the text exactly as written.
   */
  mode?: 'auto' | 'latex' | 'plain';
  /** insert: `auto` numbers the equation, other text is written as its number (`A.1`), `none` (default) leaves it without one. */
  number?: string;
  /** insert: a name to cite the equation by (`softmax`). An equation with a label is numbered. */
  label?: string;
  numberSide?: 'left' | 'right';
  id?: string;
  params?: Record<string, unknown>;
}

/**
 * What an equation operation reports: the id of the equation node.
 */
export interface EquationResult {
  id: string;
  /** The tracked changes a tracked replacement made. */
  revisionIds?: number[];
}

// Module-level counter so generated ids stay unique even within the same millisecond.
let equationIdSeq = 0;

function isEquationReproducible(): boolean {
  try {
    return resolveReproducibleMode(undefined);
  } catch {
    return true;
  }
}

function equationHash8(input: string): string {
  try {
    return crypto.createHash('sha256').update(input).digest('hex').slice(0, 8);
  } catch {
    return '00000000';
  }
}

export function assertSafeLatex(latex: string): void {
  assertNoXxe(latex, 'equation latex');
  if (/<script/i.test(latex)) {
    throw new Error('Security Error: Executable script tags are prohibited in OOXML.');
  }
}

/**
 * OX-02 DECISION: IMPLEMENT (minimal Office Math), not remove.
 *
 * Why implement: the `equation` route + `Node.type='equation'` + parser
 * `hasEquation` flags + TOON `[EQ]` surface + validator equation-count layer
 * + README/test-llm caller contracts all assume equations exist. Removing
 * would require touching `backend/ast.ts`, `backend/parser.ts`,
 * `backend/toon.ts`, `backend/validator.ts`, docs/prompts — all outside D2
 * file ownership. A minimal OMML wrapper (`w:p > m:oMathPara > m:oMath >
 * m:r > m:t`) is genuine Word-compatible math (renders in Word, survives the
 * validator's per-node equation-count check on later edits, round-trips
 * through rezip) and un-poisons sequential batches that previously always
 * threw `equation.* is not supported yet`.
 *
 * E4 (convert-then-error, graduated): `latex` is a LaTeX SUBSET (converted to
 * structural OMML by latexToOmmlElement in ooxml/omml.ts) or plain math text
 * (stored verbatim, unchanged). Backslash-bearing input runs through the
 * E4 converter (symbol table → Unicode, \frac→m:f, \sqrt→m:rad,
 * ^/_→m:sSup/m:sSub/m:sSubSup, \sum/\int→m:nary, \left..\right/|..|→m:d,
 * matrix-family \begin{...}→m:m, aligned→m:eqArr, \text/\mbox→literal runs);
 * anything the converter cannot handle (unknown environments, exotic macros,
 * nesting far beyond real formulas) throws E_VALIDATION naming the
 * construct + position + remedy, and converter output is re-validated
 * through the real validator path (sanitizeXml XXE/script gates + strict
 * re-parse + m:oMath presence) so half-converted XML is never emitted.
 * Plain-text math with NO backslashes keeps the original verbatim behavior
 * byte-identical (existing suites pin it). assertSafeLatex/XXE gates stay
 * on the input AND cover the output.
 */
function buildEquationParagraph(doc: Document, id: string, latex: string, mode?: EquationOperation['mode']): Element {
  const p = createWordElement(doc, 'w:p');
  p.setAttribute('data-astra-id', id);
  p.appendChild(buildValidatedOMathPara(doc, latex, mode));
  // Real validator path on the produced paragraph: never emit half-converted XML.
  assertValidConvertedParagraph(p);
  return p;
}

// ── E4 converter: LaTeX subset → structural OMML (packages/engine/src/ooxml/omml.ts) ──
// Tokenizer + recursive DOM builder (OMML_MAX_DEPTH bounds the recursion, loud beyond).
// Strict superset of the retired E1 mini-converter: every E1-mapped macro
// maps identically, plus matrix environments (m:m), a larger symbol table,
// \det, \quad/\qquad spacing, and \begin{array}{lcr}.

/**
 * The formulas of a paragraph that a replacement changes in place, or `undefined` when the whole paragraph becomes the
 * formula (it holds no words and at most one formula).
 */
function formulasToChange(paragraph: Element, find: string | undefined, target: string): Element[] | undefined {
  const formulas = Array.from(paragraph.getElementsByTagName('m:oMath')).filter((math) => !isDeletedMath(math));
  const bare = (latex: string): string => latex.replace(/^\s*(\$+|\\\(|\\\[)|(\$+|\\\)|\\\])\s*$|\s+/g, '');
  const read = formulas.map((math) => ommlToLatex(math) ?? Array.from(math.getElementsByTagName('m:t')).map((t) => t.textContent || '').join(''));
  const shown = (): string => read.map((latex) => `'${latex}'`).join(', ');
  if (find !== undefined) {
    const matches = formulas.filter((_, index) => bare(read[index]) === bare(find));
    if (matches.length === 0) {
      throw toError('E_VALIDATION', `No formula of '${target}' reads '${find}'`, formulas.length ? `give find as one of these: ${shown()}.` : 'leave find out: the paragraph holds no formula.');
    }
    return matches;
  }
  if (formulas.length > 1) {
    throw toError('E_VALIDATION', `'${target}' holds ${formulas.length} formulas`, `name the one to change with find, one of: ${shown()}.`);
  }
  const words = Array.from(paragraph.getElementsByTagName('w:t')).some((t) => (t.textContent ?? '').trim() !== '');
  return formulas.length === 1 && words ? formulas : undefined;
}

/** Builds the OMML body shared by insert + replace (validated before any DOM/AST mutation). */
function buildValidatedOMathPara(doc: Document, latex: string, mode?: EquationOperation['mode']): Element {
  const oMathPara = createMathElement(doc, 'm:oMathPara');
  const hasBackslash = latex.includes('\\');
  const treatAsLatex = mode === 'latex' || (mode !== 'plain' && /[\\^_]/.test(latex));
  if (treatAsLatex) {
    try {
      oMathPara.appendChild(latexToOmmlElement(doc, latex));
      return oMathPara;
    } catch (err) {
      // auto mode only: text without a backslash that the converter rejects (for
      // example `x^`) keeps verbatim storage instead of becoming a new error.
      if (mode === 'latex' || hasBackslash) throw err;
    }
  }
  // Plain-text math: stored verbatim.
  const oMath = createMathElement(doc, 'm:oMath');
  const r = createMathElement(doc, 'm:r');
  const t = createMathElement(doc, 'm:t');
  t.appendChild(doc.createTextNode(latex));
  r.appendChild(t);
  oMath.appendChild(r);
  oMathPara.appendChild(oMath);
  return oMathPara;
}

/**
 * Real validator path for converter output: XXE/script gates (extended from
 * the input gate) + strict re-parse + m:oMath presence. Anything not
 * validating throws E_VALIDATION — half-converted XML is never emitted.
 */
export function assertValidConvertedParagraph(p: Element): void {
  const xml = new XMLSerializer().serializeToString(p);
  try {
    sanitizeXml(xml);
    const strict = new DOMParser({
      errorHandler: {
        warning: (w) => { throw new Error(String(w)); },
        error: (e) => { throw new Error(String(e)); },
        fatalError: (f) => { throw new Error(String(f)); },
      },
    });
    const dom = strict.parseFromString(xml, 'text/xml');
    const root = dom.documentElement;
    if (!root || root.tagName !== 'w:p') throw new Error('converted paragraph root is not w:p');
    if (dom.getElementsByTagName('m:oMath').length < 1) throw new Error('converted paragraph lost its math content');
  } catch (err) {
    if (err instanceof Error && err.message.includes('E_VALIDATION')) throw err;
    const msg = err instanceof Error ? err.message : String(err);
    const wrapped = new Error(
      `E_VALIDATION: equation converter produced invalid OMML (${msg}). Remedy: simplify the expression, split it into smaller equations, or insert pre-built OMML instead of LaTeX.`
    );
    (wrapped as unknown as Record<string, unknown>).code = 'E_VALIDATION';
    (wrapped as unknown as Record<string, unknown>).retryable = false;
    throw wrapped;
  }
}

/** The number that an insert asks for, or undefined for an equation without one. */
function numberingOf(number: string | undefined, label: string | undefined): EquationNumber | undefined {
  const wanted = number ?? (label === undefined ? 'none' : 'auto');
  if (wanted === 'none') {
    if (label !== undefined) throw toError('E_VALIDATION', 'an equation without a number cannot have a label', "leave out number, or pass number:'auto'.");
    return undefined;
  }
  if (!/^[^\s()[\]{}]{1,20}$/.test(wanted)) {
    throw toError('E_VALIDATION', `'${wanted.slice(0, 40)}' is not an equation number`, "pass 'auto', 'none', or the number as it should read, without brackets (A.1).");
  }
  return { number: wanted, ...(label === undefined ? {} : { labels: [label] }) };
}

/** The lines of an `aligned` or `gathered` block, each as a formula of its own. */
function alignedLines(latex: string): string[] {
  const block = /^\s*\\begin\{(aligned|gathered|align\*?|split|gather)\}([\s\S]*)\\end\{\1\}\s*$/.exec(latex);
  const lines = (block?.[2] ?? latex).split(/\\\\/).map((line) => line.replace(/(?<!\\)&/g, '').trim()).filter(Boolean);
  if (lines.length < 2 || lines.length > 26 || lines.some((line) => /\\(begin|end)\{/.test(line))) {
    throw toError('E_VALIDATION', "number:'auto-sub' needs 2 to 26 lines without blocks inside them", "write them as \\begin{aligned} a &= b \\\\ c &= d \\end{aligned}, or use number:'auto'.");
  }
  return lines;
}

/** Two tables with no paragraph between them are one table to Word; equation tables may join each other, never another table. */
function separateFromTables(ast: DocumentAST, section: Section, table: Element, newId: string): void {
  const doc = table.ownerDocument as Document;
  for (const side of ['before', 'after'] as const) {
    let neighbour = side === 'before' ? table.previousSibling : table.nextSibling;
    while (neighbour && neighbour.nodeType !== 1) neighbour = side === 'before' ? neighbour.previousSibling : neighbour.nextSibling;
    const other = neighbour as Element | null;
    if (other?.tagName !== 'w:tbl' || isEquationTable(other)) continue;
    const p = createWordElement(doc, 'w:p');
    const id = `${newId}_${side}`;
    p.setAttribute('data-astra-id', id);
    table.parentNode?.insertBefore(p, side === 'before' ? table : table.nextSibling);
    const index = section.nodes.findIndex((n) => n.id === newId);
    insertIntoSection(ast.sections, section, side === 'before' ? index : index + 1, [{
      id, type: 'paragraph', xml: p, version: 1, checksum: calculateNodeChecksumSync(new XMLSerializer().serializeToString(p)),
      metadata: { text: '', hasCitation: false, hasComment: false, hasBookmark: false, hasTrackedChanges: false, hasEquation: false, hasField: false, hasImage: false, hasHyperlink: false },
    }]);
  }
}

function findNode(ast: DocumentAST, id: string): { section: Section; index: number; node: Node } | null {
  for (const section of ast.sections) {
    const index = section.nodes.findIndex(n => n.id === id);
    if (index !== -1) return { section, index, node: section.nodes[index] };
  }
  return null;
}

/** Why this LaTeX cannot be written as an equation, or undefined when it can. Nothing in the document changes. */
/** The formulas of the cells of a table that is inserted. */
export function cellFormulas(op: { action?: string; type?: unknown; headers?: unknown; rows?: unknown }): string[] {
  if (op.action !== 'insert' || op.type !== 'table') return [];
  const text = [op.headers, op.rows].flat(3).filter((cell): cell is string => typeof cell === 'string');
  // What stands in a code span is code.
  return text.flatMap((cell) => Array.from(cell.replace(/`+[^`]*`+/g, '').matchAll(/\\\(([^\n]{1,500}?)\\\)/g), (match) => match[1]));
}

export function equationProblem(doc: Document, latex: string, mode?: EquationOperation['mode']): string | undefined {
  try {
    assertSafeLatex(latex);
    buildValidatedOMathPara(doc, latex, mode);
    return undefined;
  } catch (err) {
    return (err instanceof Error ? err.message : String(err)).replace(/^\[?E_VALIDATION\]?:?\s*/, '');
  }
}

/** The equation an operation writes, from the flat fields or `params`. Undefined when it names none. */
export function equationOf(op: EquationOperation): { latex: string; mode?: EquationOperation['mode'] } | undefined {
  const raw = (op.params || {}) as Record<string, unknown>;
  const latex = raw.latex ?? op.latex;
  return typeof latex === 'string' && latex.trim() !== '' ? { latex, mode: (raw.mode ?? op.mode) as EquationOperation['mode'] } : undefined;
}

export function executeEquation(
  op: EquationOperation,
  ast: DocumentAST,
  parser?: DocxParser
): EquationResult {
  // OP-16: accept args nested under params:{} or flat (mirrors table.ts pick).
  const raw = (op.params || {}) as Record<string, unknown>;
  const pick = <T>(key: string, flat: T | undefined): T | undefined =>
    raw[key] !== undefined ? (raw[key] as T) : flat;
  const resolvedOperation = String(pick('operation', op.operation) ?? op.operation ?? '');
  const resolvedAnchor = pick('anchor', op.anchor) as string | undefined;
  const resolvedTarget = pick('target', op.target) as string | undefined;
  const resolvedLatex = pick('latex', op.latex) as string | undefined;
  const resolvedPosition = (pick('position', op.position) ?? op.position ?? 'after') as 'before' | 'after';
  const customId = pick('id', op.id) as string | undefined;
  const resolvedMode = pick('mode', op.mode) as EquationOperation['mode'];

  if (resolvedOperation !== 'insert' && resolvedOperation !== 'replace') {
    throw new Error(
      `equation.${resolvedOperation || '(missing)'} is not supported yet. Supported: insert, replace. ` +
      `Re-read the current structure with inspect_document and retry with operation 'insert' or 'replace'.`
    );
  }
  if (typeof resolvedLatex !== 'string' || resolvedLatex.trim() === '') {
    throw new Error(
      'Equation operation requires non-empty `latex`. ' +
      'Re-read the current structure with inspect_document and retry with the LaTeX source in `latex`.'
    );
  }
  const latex = resolvedLatex;
  assertSafeLatex(latex);

  if (resolvedOperation === 'insert') {
    if (!resolvedAnchor) throw new Error("Insert equation requires an anchor. Re-read the current structure with inspect_document and retry with a valid node id.");
    const found = findNode(ast, resolvedAnchor);
    if (!found) {
      throw new Error(
        `Anchor node '${resolvedAnchor}' not found for equation insertion. ` +
        `Re-read the current structure with inspect_document and retry with a valid node id.`
      );
    }
    const doc = found.node.xml.ownerDocument;
    if (!doc) throw new Error(`Anchor node '${resolvedAnchor}' has no owner document; cannot insert equation`);
    if (resolvedPosition !== 'before' && resolvedPosition !== 'after') {
      throw new Error(
        `Unknown equation insert position '${resolvedPosition}'. Supported: before, after. ` +
        `Re-read the current structure with inspect_document and retry.`
      );
    }

    const newId = customId || (isEquationReproducible()
      ? (() => {
          const base = `_eq_${equationHash8(`${resolvedAnchor ?? ''}:${resolvedPosition}:${latex}`)}`;
          const live = new Set<string>();
          try {
            for (const s of ast.sections ?? []) {
              for (const n of s.nodes ?? []) {
                if (typeof n.id === 'string' && n.id) live.add(n.id);
              }
            }
          } catch { /* best-effort */ }
          let candidate = base;
          let n = 2;
          while (live.has(candidate)) candidate = `${base}_${n++}`;
          return candidate;
        })()
      : `_eq_new_${Date.now()}_${++equationIdSeq}`);
    const numbering = numberingOf(pick('number', op.number) as string | undefined, pick('label', op.label) as string | undefined);
    const lines = numbering?.number === 'auto-sub' ? alignedLines(latex) : [latex];
    const formulas = lines.map((line) => buildEquationParagraph(doc, newId, line, lines.length > 1 ? 'latex' : resolvedMode));
    let p = formulas[0];
    if (numbering) {
      for (const label of numbering.labels ?? []) assertNewLabel(doc.getElementsByTagName('w:body')[0], bookmarkNameOf('eq', label), label);
      const side = (pick('numberSide', op.numberSide) as 'left' | 'right' | undefined) ?? 'right';
      const rows = formulas.map((formula, i) => ({
        math: formula.firstChild as Element,
        numbering: numbering.number !== 'auto-sub' ? numbering
          : i === 0 ? { number: 'auto', labels: numbering.labels, part: 'first' as const } : { number: 'same', part: 'next' as const },
      }));
      const settings = readNumberingSettings(parser);
      p = buildEquationTable(doc, rows, side, textWidthTwipsOf(found.section.pageSetup), settings);
      p.setAttribute('data-astra-id', newId);
      stampMissingParaIds(p, doc, `equation:${newId}`);
    }

    // Same-anchor 'after' inserts preserve FIFO order via a per-anchor
    // chain (mirrors insert.ts): re-validated against live DOM/AST at use,
    // dead links dropped so the next insert lands after the latest live
    // link, never after a detached ghost.
    let astSection: Section = found.section;
    let astInsertIndex = resolvedPosition === 'before' ? found.index : found.index + 1;
    let chainHost: Node | null = null;
    if (resolvedPosition === 'before') {
      found.node.xml.parentNode?.insertBefore(p, found.node.xml);
    } else {
      chainHost = found.node;
      const effectiveAnchor = appendPoint(ast, found.node).node;
      const effXml = effectiveAnchor.xml as Element;
      effXml.parentNode?.insertBefore(p, effXml.nextSibling);
      let effSection: Section = found.section;
      let effIdx = (found.section.nodes as Node[]).findIndex((n: Node) => n.id === effectiveAnchor.id);
      if (effIdx === -1) {
        for (const s of ast.sections) {
          const i = (s.nodes as Node[]).findIndex((n: Node) => n.id === effectiveAnchor.id);
          if (i !== -1) {
            effSection = s;
            effIdx = i;
            break;
          }
        }
      }
      astSection = effSection;
      astInsertIndex = effIdx !== -1 ? effIdx + 1 : found.index + 1;
    }

    const xmlStr = new XMLSerializer().serializeToString(p);
    const newNode: Node = {
      id: newId,
      type: numbering ? 'table' : 'equation',
      xml: p,
      metadata: {
        text: latex,
        hasCitation: false,
        hasComment: false,
        hasBookmark: numbering !== undefined,
        hasTrackedChanges: false,
        hasEquation: true,
        hasField: numbering?.number === 'auto',
        hasImage: false,
        hasHyperlink: false,
      },
      version: 1,
      checksum: calculateNodeChecksumSync(xmlStr),
    };
    const insertIndex = astInsertIndex;
    insertIntoSection(ast.sections, astSection, insertIndex, [newNode]);
    if (numbering) separateFromTables(ast, astSection, p, newId);
    if (chainHost) rememberAfter(chainHost, [newNode], op);
    try {
      parser?.nodeMap?.set?.(newId, p);
    } catch { /* best-effort — AST is the source of truth here */ }
    return { id: newId };
  }

  // replace
  if (!resolvedTarget) throw new Error("Replace equation requires a target. Re-read the current structure with inspect_document and retry with a valid node id.");
  const found = findNode(ast, resolvedTarget);
  if (!found) {
    throw new Error(
      `Node '${resolvedTarget}' not found for equation replacement. ` +
      `Re-read the current structure with inspect_document and retry with a valid node id.`
    );
  }
  const doc = found.node.xml.ownerDocument;
  if (!doc) throw new Error(`Node '${resolvedTarget}' has no owner document; cannot replace equation`);

  // Preserve paragraph properties (pPr) so a styled paragraph keeps its
  // style; drop other children and append the OMML run.
  // E1: build + validate the replacement FIRST so a loud converter failure
  // never leaves a half-converted target behind.
  const probe = createWordElement(doc, 'w:p');
  const replacement = buildValidatedOMathPara(doc, latex, resolvedMode);
  probe.appendChild(replacement);
  assertValidConvertedParagraph(probe);
  let targetEl = found.node.xml as Element;
  const numbered = isEquationTable(targetEl);
  if (numbered) {
    const formulas = Array.from(targetEl.getElementsByTagName('m:oMathPara'));
    if (formulas.length !== 1) {
      throw toError('E_VALIDATION', `'${resolvedTarget}' holds ${formulas.length} numbered formulas`, 'delete it and insert the equations again.');
    }
    targetEl = formulas[0].parentNode as Element;
  }
  if (targetEl.tagName !== 'w:p') {
    throw toError(
      'E_VALIDATION',
      `Cannot replace equation on node '${resolvedTarget}' of type '${found.node.type}' (tag ${targetEl.tagName}). Equation replace targets paragraph nodes.`,
      'Re-read the current structure with inspect_document and retry with a paragraph or equation node id.'
    );
  }
  // Replace keeps only the paragraph properties, so it would delete a picture, a chart, or a comment or note anchor.
  const holdsObject = ['w:drawing', 'w:pict', 'w:object', 'w:commentReference', 'w:footnoteReference', 'w:endnoteReference']
    .some((tag) => targetEl.getElementsByTagName(tag).length > 0);
  if (found.node.type === 'image' || found.node.type === 'chart' || found.node.type === 'chart3d' || holdsObject) {
    throw toError(
      'E_VALIDATION',
      `Cannot replace equation on node '${resolvedTarget}': it holds a picture, chart, comment or note anchor that the replacement would delete.`,
      "Insert the equation next to it with action 'equation' operation 'insert', or delete the object first."
    );
  }
  // A formula that stands in a sentence, or one of several, is changed by itself: the paragraph keeps the rest.
  const formula = formulasToChange(targetEl, pick('find', op.find) as string | undefined, resolvedTarget);
  const pPr = targetEl.getElementsByTagName('w:pPr')[0];
  const tracked = trackingRequested(op, ast.settings.trackChanges);
  const revisionIds: number[] = [];
  if (formula) {
    const stamp = revisionStampOf(op, ast.settings.defaultAuthor);
    const ctx = { author: stamp.author, date: stamp.date, next: () => takeRevisionId(ast) };
    for (const old of formula) {
      const fresh = Array.from(replacement.getElementsByTagName('m:oMath')).map((math) => math.cloneNode(true) as Element);
      for (const math of fresh) old.parentNode!.insertBefore(math, old.nextSibling);
      if (tracked) {
        revisionIds.push(...trackDeletedRuns([old], ctx));
        revisionIds.push(...trackInsertedRuns(fresh, ctx));
      } else {
        old.parentNode!.removeChild(old);
      }
    }
  } else if (tracked) {
    // The old equation stays and is marked deleted; the new one follows as an insertion.
    const stamp = revisionStampOf(op, ast.settings.defaultAuthor);
    const ctx = { author: stamp.author, date: stamp.date, next: () => takeRevisionId(ast) };
    revisionIds.push(...trackDeletedContent(targetEl, ctx));
    targetEl.appendChild(replacement);
    revisionIds.push(...trackInsertedRuns([replacement], ctx));
  } else {
    while (targetEl.firstChild) targetEl.removeChild(targetEl.firstChild);
    if (pPr) targetEl.appendChild(pPr);
    // appendChild MOVES the already-validated node out of the probe.
    targetEl.appendChild(replacement);
  }

  found.node.metadata.text = formula && !numbered ? textWithMath(targetEl) : latex;
  found.node.metadata.hasEquation = true;
  if (numbered || formula) found.node.checksum = calculateNodeChecksumSync(new XMLSerializer().serializeToString(found.node.xml));
  else found.node.type = 'equation';
  found.node.version += 1;
  return tracked ? { id: found.node.id, revisionIds } : { id: found.node.id };
}
