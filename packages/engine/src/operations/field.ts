import { printedPageEstimator } from '../manipulators/toc-printed-pages';
import { anchorNotFound } from './after-point';
import { END_BOOKMARK, ensureEndBookmark } from '../ooxml/end-bookmark';
import { appendRunText } from '../ooxml/paragraph-text';
import { textWidthTwipsOf } from './chart-size';
import { createWordElement } from '../ooxml/ns';
import { DocumentAST, Node, calculateNodeChecksumSync } from '../ast';
import { BaseOperation } from './base';
import { XMLSerializer } from '@xmldom/xmldom';
import * as crypto from 'crypto';
import { TOCManipulator } from '../manipulators/toc';
import { computeDocStats } from '../stats';
import { stylesFromDom } from '../ooxml/heading-level';
import { ensureTocStyles } from '../ooxml/toc-styles';
import { blockPlacementAnchor, tocWrapper } from '../ooxml/toc-wrapper';
import { stampMissingParaIds } from './insert';
import { DocxParser } from '../parser';
import { bodySectPr, insertIntoSection, lastSection, ownerDocumentOf } from '../parser/sections';
import { resolveReproducibleMode } from '../zip-hardening';
import { appendElementsToHeaderFooter, resolveHeaderFooterTarget } from './headerFooter';
import { toError } from '../errors';
import { insertReference, setLabel, type ReferenceFormat } from './reference';
import { formatParts, readNumberingSettings, writeNumberingSettings, type NumberingSettings } from './numbering-settings';
import { isEquationTable, rewriteNumbers } from './equation-table';
import { listLabels } from './list-labels';
import { paragraphOutlineLevel } from '../ooxml/heading-level';
import { fieldsIn, renumberFields, type ReferenceKind } from './numbering';

function isFieldReproducible(): boolean {
  try {
    return resolveReproducibleMode(undefined);
  } catch {
    return true;
  }
}

function fieldHash8(input: string): string {
  try {
    return crypto.createHash('sha256').update(input).digest('hex').slice(0, 8);
  } catch {
    return '00000000';
  }
}

function collectFieldLiveIds(ast: DocumentAST): Set<string> {
  const live = new Set<string>();
  try {
    for (const sec of ast.sections ?? []) {
      for (const n of sec.nodes ?? []) {
        if (typeof n.id === 'string' && n.id) live.add(n.id);
      }
    }
  } catch { /* best-effort */ }
  return live;
}

/**
 * Insert a table of contents, a page number or a word count, label something and cite it, or update the fields (`action: 'field'`).
 * `target` and `pageType` choose where a page number goes.
 */
export interface FieldOperation extends BaseOperation {
  action: 'field';
  operation: 'insertTOC' | 'insertPageNumber' | 'insertWordCount' | 'insertRef' | 'setLabel' | 'setNumbering' | 'updateFields';
  /** setNumbering: how equation numbers read, when they start again, and the words of `full` references. */
  equationFormat?: string;
  restart?: 'none' | 'heading1' | 'heading2';
  prefixes?: Partial<NumberingSettings['prefixes']>;
  anchor?: string; // Required for inserts
  /** insertRef: the character position in the paragraph where the reference goes; the end without it. */
  offset?: number;
  /** insertRef and setLabel: what is cited. */
  kind?: ReferenceKind;
  /** insertRef and setLabel: its name. */
  label?: string;
  /** insertRef: what is written. `number` by default, `mark` for a footnote. */
  format?: ReferenceFormat;
  /** insertRef: refuse a label that is not in the document, instead of writing `??`. */
  strict?: boolean;
  position?: 'before' | 'after';
  title?: string;
  levels?: number;
  /** insertTOC: the text the field shows until Word builds the entries. With it, the document needs no heading. */
  placeholderText?: string;
  // Destination store: 'body' (default) or a repeating 'header'/'footer'
  // part. A page-number field belongs in the footer so it repeats per page.
  // Accepts flat or params-nested (mirrors the pick pattern below).
  target?: 'body' | 'header' | 'footer';
  pageType?: 'default' | 'first' | 'even';
  sectionIndex?: number;
  params?: Record<string, unknown>;
}

export function executeField(op: FieldOperation, ast: DocumentAST, parser?: DocxParser): { warnings: string[] } | void {
  // OP-16: accept args nested under params:{} or flat (mirrors table.ts pick).
  const raw = (op.params || {}) as Record<string, unknown>;
  const pick = <T>(key: string, flat: T | undefined): T | undefined =>
    raw[key] !== undefined ? (raw[key] as T) : flat;
  const resolvedOperation = String(pick('operation', op.operation) ?? op.operation ?? '');
  const resolvedAnchor = pick('anchor', op.anchor) as string | undefined;
  const resolvedPosition = (pick('position', op.position) ?? op.position ?? 'after') as 'before' | 'after';
  const resolvedTitle = pick('title', op.title) as string | undefined;
  const resolvedLevels = Number(pick('levels', op.levels) ?? op.levels ?? 3);
  const waitingText = pick('placeholderText', op.placeholderText) as string | undefined;
  // Destination store resolves before any mutation: bad targets fail closed
  // here so a typo can never misplace content.
  const hfTarget = resolveHeaderFooterTarget(
    `field.${resolvedOperation}`,
    pick('target', op.target),
    pick('pageType', op.pageType),
    pick('sectionIndex', op.sectionIndex),
    parser
  );
  if (resolvedOperation === 'insertRef' || resolvedOperation === 'setLabel') {
    const kind = pick('kind', op.kind);
    const label = pick('label', op.label);
    if (!parser || !resolvedAnchor || !kind || !label) {
      throw toError('E_VALIDATION', `field.${resolvedOperation} needs anchor, kind and label`, `pass { action:'field', operation:'${resolvedOperation}', anchor:'<id>', kind:'eq', label:'softmax' }.`);
    }
    if (resolvedOperation === 'setLabel') return setLabel(resolvedAnchor, kind, label, ast, parser, pick('offset', op.offset) as number | undefined);
    return insertReference({ anchor: resolvedAnchor, kind, label, offset: pick('offset', op.offset), format: pick('format', op.format), strict: pick('strict', op.strict), mark: raw.mdMark as string | undefined }, ast, parser);
  }
  if (resolvedOperation === 'setNumbering') {
    if (!parser) return;
    const current = readNumberingSettings(parser);
    const settings: NumberingSettings = {
      equationFormat: pick('equationFormat', op.equationFormat) ?? current.equationFormat,
      restart: pick('restart', op.restart) ?? current.restart,
      prefixes: { ...current.prefixes, ...pick('prefixes', op.prefixes) },
    };
    const body = parser.getDocumentDom().getElementsByTagName('w:body')[0];
    if (formatParts(settings.equationFormat).separator !== undefined) {
      const styles = stylesFromDom(parser.getStylesDom());
      const labels = listLabels(body, ast.numbering, styles);
      if (![...labels.keys()].some((paragraph) => paragraphOutlineLevel(paragraph, styles) === 1)) {
        throw toError('E_VALIDATION', 'a number with {chapter} needs numbered Heading 1 paragraphs', "number the headings first ({ action:'list', operation:'create', listType:'outline', target:[ids] }).");
      }
    }
    writeNumberingSettings(parser, settings, ast);
    if (settings.equationFormat !== current.equationFormat || settings.restart !== current.restart) {
      rewriteNumbers(body, settings);
      for (const node of ast.sections.flatMap((section) => section.nodes)) {
        if (isEquationTable(node.xml as Element)) node.checksum = calculateNodeChecksumSync(new XMLSerializer().serializeToString(node.xml as Element));
      }
    }
    return;
  }
  if (resolvedOperation === 'updateFields') {
    if (parser) updateFields(ast, parser);
    return;
  }

  if (resolvedOperation.startsWith('insert')) {
    // With no anchor the field goes to the end of the document: the last section.
    let targetSection = lastSection(ast.sections);
    let insertIndex = targetSection ? targetSection.nodes.length : 0;
    let anchorNode: Node | undefined = undefined;

    if (resolvedAnchor) {
      for (const section of ast.sections) {
        const idx = section.nodes.findIndex(n => n.id === resolvedAnchor);
        if (idx !== -1) {
          targetSection = section;
          insertIndex = resolvedPosition === 'before' ? idx : idx + 1;
          anchorNode = section.nodes[idx];
          break;
        }
      }
      // A header or footer field is placed by its part, so only a field of the body needs the anchor.
      if (!anchorNode && hfTarget.target === 'body') throw anchorNotFound(resolvedAnchor);
    }

    if (!targetSection) throw new Error("No section found for field insertion");
    const doc = targetSection.nodes[0]?.xml?.ownerDocument || ownerDocumentOf(ast.sections);
    if (!doc) throw new Error("Cannot resolve owner XML document");

    if (resolvedOperation === 'insertTOC') {
      if (hfTarget.target !== 'body') {
        throw new Error(
          `E_VALIDATION: field.insertTOC target '${hfTarget.target}' is not supported (a table of contents is a multi-paragraph body outline). ` +
            `Remedy: omit target (or pass target:'body') to place the TOC in the body; use target:'footer' only for field.insertPageNumber/field.insertWordCount.`
        );
      }
      // Routed through the TOC deterministic path: no wall-clock mint here.
      // generateTOCNode mints a content-seeded id by default and wall-clock
      // only when opted out, so identical input stays byte-identical.
      const fieldId = undefined as unknown as string | undefined;
      // The page numbers written here are estimates unless a renderer supplied the pages. The parser's own page map is
      // an estimate too (it counts lines), so it is passed as one: the entries are labelled with where the numbers came
      // from, and a render with LibreOffice replaces them with its own (see visual/toc-pages.ts).
      let rendererMap: Record<string, number> | undefined;
      let estimatedMap: Record<string, number> | undefined;
      try {
        const maybeSummary = parser?.getStructuralSummary?.();
        if (maybeSummary?.nodePages && typeof maybeSummary.nodePages === 'object') {
          if (maybeSummary.pageMapSource === 'renderer') rendererMap = maybeSummary.nodePages;
          else estimatedMap = maybeSummary.nodePages;
        }
      } catch { rendererMap = undefined; }
      const levels = resolvedLevels || 3;
      const printedPage = printedPageEstimator(doc.getElementsByTagName('w:body')[0], estimatedMap);
      const entries = waitingText !== undefined ? [] : TOCManipulator.scanHeadings(ast, levels, rendererMap, stylesFromDom(parser?.getStylesDom()), estimatedMap, printedPage);
      const tocNodes = TOCManipulator.generateTOCNode(doc, resolvedTitle || 'Table of Contents', entries, fieldId, levels, textWidthTwipsOf(targetSection.pageSetup), waitingText);

      for (const n of tocNodes) stampMissingParaIds(n.xml, doc, `toc:${n.id}`);

      // The heading and entry styles: added when the document lacks them, so the entries do not look like body text.
      ensureTocStyles(parser?.getStylesDom() ?? null, levels);

      // Word's own table of contents is a block-level content control of the "Table of Contents" gallery; with that
      // wrapper Word offers it as one (Update Table, the tab at the top left).
      const wrapper = tocWrapper(doc, tocNodes);

      // Insert into live DOM preserving sibling order
      if (anchorNode && anchorNode.xml && anchorNode.xml.parentNode) {
        // An anchor inside another table of contents places the new one beside that control, never inside it.
        const place = blockPlacementAnchor(anchorNode.xml as Element, resolvedPosition === 'before' ? 'before' : 'after', anchorNode.id);
        const parent = place.parentNode as globalThis.Node;
        parent.insertBefore(wrapper, resolvedPosition === 'before' ? place : place.nextSibling);
      } else {
        const body = doc.getElementsByTagName('w:body')[0];
        if (body) {
          // The body's own sectPr: a section break paragraph carries one too, and it is not a child of the body.
          body.insertBefore(wrapper, bodySectPr(body));
        }
      }

      if (parser) {
        for (const n of tocNodes) {
          parser.nodeMap?.set(n.id, n.xml);
        }
      }

      insertIntoSection(ast.sections, targetSection, insertIndex, tocNodes).version += 1;

      // Enable updateFields in Word settings so Word recalculates exact page numbers on open
      TOCManipulator.enableWordAutoUpdateFields(parser);
      return entries.length > 0 && !entries.every((entry) => entry.pageSource === 'renderer')
        ? { warnings: ['Baked TOC page numbers are estimates; Word recalculates on open (updateFields).'] }
        : undefined;
    }

    if (resolvedOperation === 'insertPageNumber' || resolvedOperation === 'insertWordCount') {
      const instr = resolvedOperation === 'insertPageNumber' ? 'PAGE' : 'NUMWORDS';
      const fieldId = isFieldReproducible()
        ? (() => {
            const base = `field_${fieldHash8(`${resolvedOperation}:${resolvedAnchor ?? ''}:${hfTarget.target}:${resolvedPosition}`)}`;
            const live = collectFieldLiveIds(ast);
            let candidate = base;
            let n = 2;
            while (live.has(candidate)) candidate = `${base}_${n++}`;
            return candidate;
          })()
        : `field_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;

      // Header/footer routing: the field paragraph is appended to the part
      // (repeating per page) instead of the body (rendering once). Uses the
      // house complex-field shape (fldChar begin/instrText/end) so renderers
      // evaluate it like manipulator-built footers.
      // The result Word shows until it updates the field: what this engine counts or estimates.
      if (hfTarget.target === 'header' || hfTarget.target === 'footer') {
        const ownerDoc = targetSection.nodes[0]?.xml?.ownerDocument
          || ownerDocumentOf(ast.sections);
        if (!ownerDoc) throw new Error("Cannot resolve owner XML document");
        const partPara = buildHeaderFooterFieldParagraph(
          ownerDoc,
          hfTarget.target,
          resolvedOperation === 'insertPageNumber' ? 'pageNumber' : 'wordCount',
          computeDocStats(ast).words
        );
        // Batch-time preflight: header/footer parts persist verbatim (the
        // save path strips session ids from document.xml only), so a
        // session-only attribute here would pass the batch and die at the
        // validator-gated save. Fail fast with the true error instead.
        assertHeaderFooterParagraphClean(partPara, resolvedOperation, hfTarget.target);
        if (resolvedOperation === 'insertPageNumber' && parser) ensureEndBookmark(parser.getDocumentDom());
        appendElementsToHeaderFooter(ast, parser, [partPara], {
          targetType: hfTarget.target,
          pageType: hfTarget.pageType,
          sectionIndex: hfTarget.sectionIndex
        });
        return;
      }

      const shown = resolvedOperation === 'insertPageNumber'
        ? estimatedPage(ast, parser, doc, anchorNode?.id)
        : String(computeDocStats(ast).words);

      const p = createWordElement(doc, 'w:p');
      p.setAttribute('data-astra-id', fieldId);

      // Valid hierarchy: w:p -> w:fldSimple -> w:r -> w:t
      const fldSimple = createWordElement(doc, 'w:fldSimple');
      fldSimple.setAttribute('w:instr', instr);
      // Word keeps a stored result until the field is updated; dirty makes it update when the file is opened.
      fldSimple.setAttribute('w:dirty', 'true');
      const r = createWordElement(doc, 'w:r');
      const t = createWordElement(doc, 'w:t');
      t.textContent = shown;
      r.appendChild(t);
      fldSimple.appendChild(r);
      p.appendChild(fldSimple);

      const newNode: Node = {
        id: fieldId,
        type: 'paragraph',
        xml: p,
        metadata: {
          text: shown,
          hasCitation: false,
          hasComment: false,
          hasBookmark: false,
          hasTrackedChanges: false,
          hasEquation: false,
          hasField: true,
          hasImage: false,
          hasHyperlink: false
        },
        version: 1,
        checksum: calculateNodeChecksumSync(new XMLSerializer().serializeToString(p))
      };

      insertIntoSection(ast.sections, targetSection, insertIndex, [newNode]).version += 1;

      // Insert into live DOM adjacent to the anchor node (mirrors insertTOC pattern above)
      if (anchorNode && anchorNode.xml && anchorNode.xml.parentNode) {
        if (resolvedPosition === 'before') {
          anchorNode.xml.parentNode.insertBefore(p, anchorNode.xml);
        } else {
          anchorNode.xml.parentNode.insertBefore(p, anchorNode.xml.nextSibling);
        }
      } else {
        const body = doc.getElementsByTagName('w:body')[0];
        if (body) {
          body.insertBefore(p, bodySectPr(body));
        }
      }

      if (parser) {
        parser.nodeMap?.set(fieldId, p);
      }
      return;
    }
  }

  throw new Error(`field.${resolvedOperation} is not supported yet`);
}

/** Computes the numbers and references again, and asks Word to compute, on opening, what only a layout can know. */
function updateFields(ast: DocumentAST, parser: DocxParser): void {
  const body = parser.getDocumentDom().getElementsByTagName('w:body')[0];
  renumberFields(body, { styles: stylesFromDom(parser.getStylesDom()), numbering: ast.numbering });
  const exact = new Set(['SEQ', 'REF', 'NOTEREF', 'STYLEREF', 'PAGEREF']);
  const layout = fieldsIn(body).some((field) => !exact.has(field.instruction.trim().split(/\s+/)[0]?.toUpperCase()));
  const marginal = [...Object.values(ast.headers ?? {}), ...Object.values(ast.footers ?? {})].some((part) => part.xml && fieldsIn(part.xml).length > 0);
  if (layout || marginal) TOCManipulator.enableWordAutoUpdateFields(parser);
}

/**
 * Batch-time preflight for header/footer part writes: scans the built
 * paragraph subtree for session-only tracking attributes the document
 * validator rejects. Throws E_VALIDATION naming the field op and the part
 * so the batch fails fast instead of the save.
 */
function assertHeaderFooterParagraphClean(
  root: Element,
  operation: string,
  targetType: 'header' | 'footer'
): void {
  const stack: Element[] = [root];
  while (stack.length > 0) {
    const el = stack.pop() as Element;
    if (typeof el.hasAttribute === 'function' && el.hasAttribute('data-astra-id')) {
      throw toError(
        'E_VALIDATION',
        `field.${operation} target '${targetType}' carries a session-only tracking attribute the validator rejects in the ${targetType} part. ` +
        `Remedy: rebuild the ${targetType} content without session ids (re-run the field.${operation} op), then retry save_document.`
      );
    }
    const kids = el.childNodes;
    for (let i = 0; i < kids.length; i++) {
      if (kids[i].nodeType === 1) stack.push(kids[i] as Element);
    }
  }
}

/** The page the anchor is on, or the last page, as the section there numbers it: the estimate a table of contents uses. */
function estimatedPage(ast: DocumentAST, parser: DocxParser | undefined, doc: Document, anchor: string | undefined): string {
  const pages = parser?.getStructuralSummary().nodePages;
  const id = anchor ?? lastSection(ast.sections)?.nodes.slice(-1)[0]?.id;
  const physical = id === undefined ? undefined : pages?.[id];
  if (id === undefined || physical === undefined) return String(computeDocStats(ast).pages);
  return String(printedPageEstimator(doc.getElementsByTagName('w:body')[0], pages)(id, physical));
}

/**
 * Builds a centered (footer) / right-aligned (header) paragraph carrying a
 * page-number ("Page X of Y") or word-count ("Words: N") complex field. The
 * caller appends it to the header/footer part where it repeats per page.
 * Carries no session id: header/footer parts persist verbatim (the save path
 * strips session ids from document.xml only), so any non-OOXML attribute
 * here fails schema validation at save.
 */
function buildHeaderFooterFieldParagraph(
  doc: Document,
  targetType: 'header' | 'footer',
  kind: 'pageNumber' | 'wordCount',
  words: number
): Element {
  const p = createWordElement(doc, 'w:p');
  const pPr = createWordElement(doc, 'w:pPr');
  const jc = createWordElement(doc, 'w:jc');
  jc.setAttribute('w:val', targetType === 'header' ? 'right' : 'center');
  pPr.appendChild(jc);
  p.appendChild(pPr);

  const addTextRun = (text: string): void => {
    const r = createWordElement(doc, 'w:r');
    appendRunText(r, text);
    p.appendChild(r);
  };
  // Every field carries the text to show. A page field in a header is worked out by Word as it lays the pages out; a word count is
  // not, so it is marked for an update when the file is opened.
  const addField = (instr: string, result: string, dirty = false): void => {
    const begin = createWordElement(doc, 'w:r');
    const beginChar = createWordElement(doc, 'w:fldChar');
    beginChar.setAttribute('w:fldCharType', 'begin');
    if (dirty) beginChar.setAttribute('w:dirty', 'true');
    begin.appendChild(beginChar);
    p.appendChild(begin);
    const instrRun = createWordElement(doc, 'w:r');
    const instrText = createWordElement(doc, 'w:instrText');
    instrText.setAttribute('xml:space', 'preserve');
    instrText.textContent = ` ${instr} `;
    instrRun.appendChild(instrText);
    p.appendChild(instrRun);
    const separate = createWordElement(doc, 'w:r');
    const separateChar = createWordElement(doc, 'w:fldChar');
    separateChar.setAttribute('w:fldCharType', 'separate');
    separate.appendChild(separateChar);
    p.appendChild(separate);
    addTextRun(result);
    const end = createWordElement(doc, 'w:r');
    const endChar = createWordElement(doc, 'w:fldChar');
    endChar.setAttribute('w:fldCharType', 'end');
    end.appendChild(endChar);
    p.appendChild(end);
  };

  if (kind === 'pageNumber') {
    addTextRun('Page ');
    addField('PAGE', '1');
    addTextRun(' of ');
    // As the token {pages} does: the number of the last page of this numbering, which NUMPAGES (the count of sheets) is not once a section starts at 4.
    addField(`PAGEREF ${END_BOOKMARK} \\h`, '1');
  } else {
    addTextRun('Words: ');
    addField('NUMWORDS', String(words), true);
  }
  return p;
}

