import { END_BOOKMARK, keepEndBookmark } from './ooxml/end-bookmark';
import { stampWordIds, stampWordIdsInXml } from './ooxml/word-ids';
import { SETTINGS_PART, settingsFlag } from './ooxml/settings';
import { blockFacts, blockType } from './parser/block-facts';
import { numberingRuns, runBookmark } from './ooxml/page-runs';
import { writeParagraphText } from './ooxml/run-model';
import { headingLevelOfStyle, headingLevelOfStyleId, ownParagraphStyleId } from './heading-style';
import { relationshipElements, createRelationshipElement } from './ooxml/relationships-dom';
import { firstFreeRevisionId, maxRevisionId, REVISION_TAGS, takeRevisionId } from './ooxml/revision-ids';
import { countRevisions, resolveRevisions, listRevisions, readRevision, expandMoveSelection, expandChangeSelection, keepRowCellMarks, groupChanges, expandCellSelection, expandRowSelection, expandContainedSelection, type RevisionResolution, type UnresolvedRevision, type RevisionSelector } from './ooxml/revisions';
import { commentThreadMap, commentThreadsCoveredBy, deleteCommentThread, listComments } from './ooxml/comments';
import path from 'path';
import AdmZip from './adm-zip-safe';
import { XMLSerializer } from '@xmldom/xmldom';
import { DOMParser } from './ooxml/dom-parser';
import { DocumentAST, Node as AstNode, calculateNodeChecksumSync, checksumOnRead } from './ast';
import { canonicalizeDocumentDom, canonicalizePartXml, generateValidParaId } from './ooxml/schema-order';
import { normalizeDocumentDom, normalizePartXml, previewDocumentDom } from './ooxml/normalize';
import { appendRunText, hasWords, visibleText } from './ooxml/paragraph-text';
import { collectAuthoredMarkup, declareIgnorableExtensions, withoutSessionIds } from './ooxml/preserve';
import { crc32 } from 'node:zlib';
import { createWordElement } from './ooxml/ns';
import { textWithMath } from './ooxml/math-text';
import { validateDocxBuffer, ValidationResult, type OfficeVersion } from './ooxml/validator-gate';
import { NumberingManipulator, NUMBERING_REL_TYPE } from './manipulators/numbering';
import { RelationshipsManipulator } from './manipulators/relationships';
import { CorePropertiesManipulator, parseCorePropertiesXml, registerExistingCorePropertiesPart } from './manipulators/core-properties';
import { StylePalette, extractStylePalette } from './ooxml/styles';
import { clampZipEntryTimes, checkZipBombCeilings, resolveDeterministicZipDate, clampCorePropertiesDates, resolveReproducibleMode } from './zip-hardening';
import { restampCoreProperties, retypeMainPartAsDocument, TEMPLATE_CUSTOM_NOTE, withoutBuiltInTemplateMarker } from './templates/custom-template';
import { AUTHOR_ENV, deterministicRevisionIso, resolveDefaultAuthor } from './ooxml/track-changes-emitter';
import { newDocumentParts, TEMPLATE_NAMES } from './ooxml/new-document-parts';
import { assertNoXxe, assertNoXxeAdjacent } from './ooxml/xxe-guard';
import { decodeXmlPart } from './ooxml/part-text';
import { PrefixRefusal, canonicaliseBufferMap, canonicalisePart, ingestPrefixes, looksUtf16, type Rename } from './ooxml/prefix-canonicaliser';
import { headerFooterRefIds, pruneOrphanedHeaderFooters, type PruneResult } from './parser/header-footer-prune';
import { assignPartParagraphIds, NOTE_PARTS, idPartNames, stampPartParagraphIds, type PartParagraphIds } from './parser/part-para-ids';
import {
  pruneUnusedDrawingParts,
  snapshotDrawingUse,
  type DrawingPruneResult,
  type DrawingUseBefore,
  type RelationshipView,
} from './ooxml/prune-unused-parts';
import { isRogueZipEntry, isBlockedExecutableEntry } from './sanitizer';
import {
  MacroEntryStore,
  applyMacroStrip,
  findMacroPartNames,
  macroChoiceError,
  macroRefusalError,
} from './sanitizer';
import { readDocxFileBuffer, getMimeType } from './parser/io';
import { toError } from './errors';
import { buildTemplate } from './templates';
import { closestNames } from './closest-names';
import { applyPageToAllSections, resolveNewPage, type NewPageOptions } from './templates/page';
import { pageMarginsOf, templateLookOf } from './style-guide/template-look';
import { applyGuideHeaderFooter } from './style-guide/apply-header-footer';
import { applyGuideToTemplateStyles } from './style-guide/apply-template-file';
import type { StyleGuideConfig } from './style-guide/types';
import { assertWordPrefix } from './ooxml/word-prefix-guard';
import type { PackageReport } from './package-report';
import { addNodeInDocumentOrder, bodySectPr, listFileSections, splitIntoSections } from './parser/sections';
import {
  chartElementDescendants,
  chartPointTextsByIndex,
  chartScatterXValuesBySeries,
  chartTitleElement,
  detectChartKindFromXml,
  findPlotElementLocalNames,
  hasPlotLocalName,
  pairScatterPointTexts,
  scatterSeriesXList,
  scatterXOnlyValues,
} from './parser/factory';
import { readChartFloating, readChartStyle, type ChartStyle } from './operations/chart-style';
import type {
  DocxParserMacroOptions,
  DocxZipAdapter,
  TableMetadata,
  StructuralSummary,
  DocumentSnapshot,
} from './parser/types';
import {
  isValidParaId,
  W14_NS,
  XMLNS_NS,
  parserNowMs,
  parserRandomUnit,
  findDuplicateParaIds,
  findParagraphsToRenumber,
} from './parser/para-ids';
import type { DuplicateParaId } from './parser/para-ids';
import { buildEmbeddedNodePages, inDocumentOrder } from './parser/node-pages';
import {
  invalidPackageError,
  readPartData,
  invalidXmlError,
} from './parser/package-errors';
import {
  nodeHasTrackedChanges,
} from './parser/dom-utils';
import {
  partNameForRelationshipTarget,
  contentTypeForRelationship,
} from './parser/rel-utils';
import { getNodeFromAST } from './parser/ast-utils';
import { readTableGrid, rowCells, tableRows, namingParagraph } from './ooxml/table-grid';
import { detectPersistedCallout } from './parser/callout';
import { hasLiveNumberingForSync } from './parser/numbering';

export { readDocxFileBuffer, getMimeType };
export { SECT_PR_CHILD_ORDER, upsertSectPrChild, linesPerPageFromSectPr } from './parser/sect-pr';
export { detectBar2DChartTypeFromXml, detectChartKindFromXml, findPlotElementLocalNames } from './parser/factory';
export type {
  DocxParserMacroOptions,
  DocxZipAdapter,
  TableMetadata,
  StructuralSummary,
  DocumentSnapshot,
} from './parser/types';
export {
  isValidParaId,
  W14_NS,
  setParserClockForTests,
  setParserRandomForTests,
  resetParserClockForTests,
  findDuplicateParaIds,
  elementXPath,
  paragraphXPath,
} from './parser/para-ids';
export type { DuplicateParaId } from './parser/para-ids';
export { buildEmbeddedNodePages } from './parser/node-pages';
export {
  nodeHasTrackedChanges,
  findDirectChild,
  getOrCreateChild,
  unwrapElement,
} from './parser/dom-utils';
export {
  partNameForRelationshipTarget,
  contentTypeForRelationship,
} from './parser/rel-utils';
export { getNodeFromAST } from './parser/ast-utils';
export { hasLiveNumberingForSync } from './parser/numbering';

/**
 * Document factories (moved from ./parser/factory: they need the
 * DocxParser value, and importing it there created an ESM value cycle
 * parser <-> factory. Defined here they use the local class directly).
 */
export function createEmptyDocument(templateType: string = 'blank', options?: { page?: NewPageOptions }): DocxParser {
  return DocxParser.createNewDocument(templateType, options);
}

/**
 * The bytes of a new document from a built-in template, ready to write to a file. Same as `DocxParser.createNewDocument(templateType, options).rezip()`.
 */
export function createBlankDocxBuffer(templateType: string = 'blank', options?: { page?: NewPageOptions }): Buffer {
  return DocxParser.createNewDocument(templateType, options).rezip();
}

/**
 * The check that refused a save. The only one now is `duplicate-paraid`, a repeated paragraph id.
 */
export type SaveGuardKind = 'duplicate-paraid';

function guardKindOf(err: unknown): SaveGuardKind | null {
  const g = (err as { astraGuard?: unknown } | null | undefined)?.astraGuard;
  return g === 'duplicate-paraid' ? g : null;
}

/**
 * Maps a fail-closed save-guard refusal to schema-gate error entries so
 * `validateOOXML()` keeps its result contract (`{ok:false}` instead of a
 * throw) for content refusals. Returns null for any other throw (integrity,
 * XXE, macro gates still throw, exactly as before). Both `xpath` and
 * `xPath` casings ride along (CLI reads both).
 */
export function guardFailureToValidationErrors(
  err: unknown
): Array<{ description: string; xpath: string; xPath: string; id?: string; errorType: string }> | null {
  const kind = guardKindOf(err);
  if (kind === 'duplicate-paraid') {
    const dups = (err as { duplicates?: unknown } | null | undefined)?.duplicates;
    const list: DuplicateParaId[] = Array.isArray(dups)
      ? (dups as DuplicateParaId[]).filter(
          (d): d is DuplicateParaId =>
            !!d && typeof (d as DuplicateParaId).paraId === 'string' && Array.isArray((d as DuplicateParaId).xPaths)
        )
      : [];
    return list.slice(0, 10).map((d) => {
      const at = d.xPaths[0] ?? '//w:p';
      return {
        description:
          `duplicate w14:paraId "${d.paraId}" on ${d.count} paragraphs (at ${at}): ` +
          `delete the repeat paragraph (session id ${d.paraId}_dup — see inspect_document) and reinsert its text for a fresh id`,
        xpath: at,
        xPath: at,
        id: d.paraId,
        errorType: 'DuplicateParaId',
      };
    });
  }
  return null;
}

/**
 * What a save does with paragraphs that share a w14:paraId. `refuse` stops the save
 * with the duplicate guard error; `renumber` gives each later copy a new id and logs it.
 * The library default is `refuse`. The CLI and the MCP server switch to `renumber`
 * unless strict validation is on.
 */
export type DuplicateParaIdPolicy = 'refuse' | 'renumber';
let duplicateParaIdPolicy: DuplicateParaIdPolicy = 'refuse';
export function setDuplicateParaIdPolicy(policy: DuplicateParaIdPolicy): void {
  duplicateParaIdPolicy = policy;
}
export function getDuplicateParaIdPolicy(): DuplicateParaIdPolicy {
  return duplicateParaIdPolicy;
}

export { headingLevelOfStyle };

/**
 * DN3 ingress: rewrites every XML part that binds a table namespace to a non-canonical prefix, in a staging
 * map, and writes the replacements only when every part passed. Throws `E_VALIDATION` (nothing written) otherwise.
 */
function canonicalisePackageParts(zip: AdmZip): Array<{ part: string; renames: Rename[] }> {
  const parts: Array<[string, string]> = [];
  const utf16 = new Set<string>();
  for (const entry of zip.getEntries()) {
    const name = entry.entryName;
    if (entry.isDirectory || isRogueZipEntry(name) || isBlockedExecutableEntry(name) || !name.toLowerCase().endsWith('.xml')) continue;
    const data = readPartData(entry, name);
    const text = decodeXmlPart(data);
    if (looksUtf16(data)) utf16.add(name);
    parts.push([name, text]);
  }
  let result;
  try {
    result = ingestPrefixes(parts, utf16);
  } catch (err) {
    if (err instanceof PrefixRefusal) throw toError('E_VALIDATION', err.message.replace(/^E_VALIDATION: /, ''), 'open the file in Word and save it again, then retry');
    throw err;
  }
  for (const [name, text] of result.changed) zip.updateFile(name, Buffer.from(text, 'utf8'));
  return result.report;
}

/** Stages the snapshot through the ingress; returns the same map when nothing needs a rewrite, else a copy. */
function canonicaliseSnapshot(snapshot: Map<string, Buffer>): Map<string, Buffer> {
  try {
    return canonicaliseBufferMap(snapshot, (name) => isRogueZipEntry(name) || isBlockedExecutableEntry(name)).files;
  } catch (err) {
    if (err instanceof PrefixRefusal) throw toError('E_VALIDATION', err.message.replace(/^E_VALIDATION: /, ''), 'open the file in Word and save it again, then retry');
    throw err;
  }
}

function canonicaliseText(xml: string, part: string): string {
  try {
    return canonicalisePart(xml, part).xml;
  } catch (err) {
    if (err instanceof PrefixRefusal) throw toError('E_VALIDATION', err.message.replace(/^E_VALIDATION: /, ''), 'open the file in Word and save it again, then retry');
    throw err;
  }
}

export interface RestoreOptions {
  /** Registers a core properties part that an incomplete older snapshot leaves unlisted. */
  registerCoreProperties?: boolean;
  /**
   * The snapshot is a state that was saved before (a revert or redo target), so the next save keeps its bytes.
   * A rollback of unsaved edits leaves this off, so their parts are still normalised when saved.
   */
  asSaved?: boolean;
}

/** The page and look of a new built-in template. The guide gives the look and the caller's own page wins: an explicit margin is never replaced by the margin of a guide. */
export function templatePageAndLook(name: string, callerPage?: NewPageOptions, guide?: StyleGuideConfig) {
  const guideMargins = callerPage?.margins === undefined ? pageMarginsOf(guide) : undefined;
  // The paper of the guide too, unless the caller names one.
  const guideSize = callerPage?.size === undefined ? guide?.layout.pageSize : undefined;
  const asked = guideSize === undefined && guideMargins === undefined
    ? callerPage
    : { ...callerPage, ...(guideSize === undefined ? {} : { size: guideSize }), ...(guideMargins === undefined ? {} : { margins: guideMargins }) };
  const { page, warnings } = resolveNewPage(name, asked);
  const guideLook = templateLookOf(guide);
  warnings.push(...guideLook.notes);
  return { page, look: guideLook.look, warnings };
}

/** The colour a chart series is drawn in: the fill of its own shape properties, or of its line. A theme colour has no value to give. */
function seriesFillColor(series: Element): string | undefined {
  const child = (of: Element | undefined, name: string): Element | undefined =>
    of ? (Array.from(of.childNodes) as Element[]).find((node) => node.localName === name) : undefined;
  const shape = child(series, 'spPr');
  const fill = child(shape, 'solidFill') ?? child(child(shape, 'ln'), 'solidFill');
  return child(fill, 'srgbClr')?.getAttribute('val') || undefined;
}

/**
 * Opens a .docx file and gives access to its contents. The package is read once; edits go through `OperationEngine` and are written out with `rezip()`.
 *
 * ```ts
 * const parser = new DocxParser(readFileSync('report.docx'));   // or a path
 * const ast = await parser.getAST();                            // paragraphs and tables, each with a stable id
 * const bytes = parser.rezip();                                 // the edited package, as a Buffer
 * ```
 *
 * `DocxParser.createNewDocument(template)` starts from a built-in template instead. The members listed on this page are the supported ones.
 * The class has more public members, used by the ASTra command-line tool and MCP server. They may change in any release.
 */
export class DocxParser {
  /** Parts rewritten to the usual prefixes at open (DN3). Empty for a canonical package. */
  public canonicalisedParts: Array<{ part: string; renames: Rename[] }> = [];
  /** Warnings from making a new document: a page that is valid but a poor fit for its template. Empty for an opened file. */
  public newDocumentWarnings: string[] = [];
  private packageSigned = false;

  /**
   * What the open found out about the package: rewritten prefixes and a digital signature. Empty for a canonical, unsigned package.
   *
   * @public
   */
  public getPackageReport(): PackageReport {
    return {
      canonicalised: this.canonicalisedParts.map((p) => ({
        part: p.part,
        from: p.renames.map((r) => r.from),
        to: p.renames.map((r) => r.to),
      })),
      signed: this.packageSigned,
    };
  }
  private zip: AdmZip;
  private documentDom: Document;
  private stylesDom: Document | null = null;
  private parser: DOMParser;
  /** Checksum and length of every Word XML part as last read or written: a part that still matches is unchanged. */
  private storedParts = new Map<string, string>();
  /** The document and styles DOMs as they were then, serialized, to tell whether a save would change them. */
  private storedDoms: { document: string; styles: string | null } = { document: '', styles: null };
  /** Valid markup the file held that saving would otherwise rewrite (see ooxml/preserve). */
  private readonly authoredMarkup = new Set<string>();
  private serializer: XMLSerializer;
  /** Public so operation executors can register synthesized nodes (partial
   * test doubles may also carry this map; call sites tolerate absence). */
  nodeMap: Map<string, Element> = new Map();
  /**
   * Identity recursion: stable ids for table-cell content (w:tr/w:tc
   * paragraphs and nested tables). These live in the SAME nodeMap (shared
   * paraId pool + dup-suffix loops, so no collisions with body-level ids)
   * but are tracked here so root-level consumers — getStructuralSummary,
   * getAST, getTrackedNodeIds — keep exact legacy behavior (cell ids stay
   * resolvable via getNode/readNode/updateNode for traceability).
   */
  private cellScopedIds: Set<string> = new Set();
  private readonly sharedEntryBytes = new WeakMap<object, Buffer>();
  private readonly watchedEntries = new WeakSet<object>();
  /** Table ids this parser made from a paragraph id; an id a caller chose is kept as it is. */
  private derivedTableIds: Set<string> = new Set();
  private mediaCache: Record<string, { base64: string; mimeType: string }> | null = null;

  /**
   * R-10: names of rogue zip entries dropped at parse/save ingress, in
   * arrival order (accessor returns a sorted copy, mirroring the sanitize
   * report). The drop predicate is shared with sanitize by importing
   * isRogueZipEntry/isBlockedExecutableEntry (no duplicated logic): rogue
   * path shapes plus denied executables take the same silent drop+count
   * path here so batch round-trips cannot preserve what sanitize removes.
   * Drops are by entry object without reading entry bytes, so hostile
   * payloads are never decompressed or written anywhere.
   */
  private droppedRogueEntries: string[] = [];

  /**
   * Macro/active-content gate state (refuse-default). Every open (constructor)
   * and every save (`rezip`, incl. the `validateOOXML` gate) enforces the
   * instance disposition: refuse throws `E_VALIDATION` naming the parts,
   * allow preserves them byte-identical, strip removes them with accounting
   * below. Unreferenced `oleObject*.bin` parts stay legit (rel-corroborated
   * detection, see sanitizer).
   */
  private macroMode: 'refuse' | 'allow' | 'strip' = 'refuse';
  /** Macro parts present in the live package (allow mode; [] after a strip). */
  private macroPartNames: string[] = [];
  /** Macro entries removed by strip dispositions, in arrival order. */
  private droppedMacroEntries: string[] = [];

  /** Records a dropped rogue entry name once (deduped, additive only). */
  private noteDroppedRogueEntry(entryName: string): void {
    if (!this.droppedRogueEntries.includes(entryName)) {
      this.droppedRogueEntries.push(entryName);
    }
  }

  /**
   * Deletes every rogue entry currently in the live zip (skips directories,
   * never reads entry data) and records each name. Returns the names newly
   * recorded by this call. Legit parts are untouched: only entries matching
   * the shared sanitizer predicates are removed.
   */
  private purgeRogueZipEntries(): string[] {
    const added: string[] = [];
    for (const entry of [...this.zip.getEntries()]) {
      if (entry.isDirectory) continue;
      const name = entry.entryName;
      if (!isRogueZipEntry(name) && !isBlockedExecutableEntry(name)) continue;
      try {
        this.zip.deleteFile(entry);
      } catch {
        continue;
      }
      if (!this.droppedRogueEntries.includes(name)) {
        this.droppedRogueEntries.push(name);
        added.push(name);
      }
    }
    return added;
  }

  /**
   * Deletes every macro entry currently in the live zip under a strip
   * disposition (bins + companions + macro-only rel files) and sweeps macro
   * Relationship elements / content-type overrides from kept files. Returns
   * the names newly recorded by this call.
   */
  private purgeMacroParts(): string[] {
    const added: string[] = [];
    const store: MacroEntryStore = {
      names: () => this.zip.getEntries().filter((e) => !e.isDirectory).map((e) => e.entryName),
      readText: (name: string) => {
        try {
          const e = this.zip.getEntry(name);
          return e ? e.getData().toString('utf8') : null;
        } catch {
          return null;
        }
      },
      remove: (name: string) => {
        const e = this.zip.getEntry(name);
        if (e) {
          try {
            this.zip.deleteFile(e);
          } catch {
            /* best-effort */
          }
        }
      },
      writeText: (name: string, text: string) => {
        this.zip.updateFile(name, Buffer.from(text, 'utf8'));
      },
    };
    const { removed } = applyMacroStrip(store);
    for (const name of removed) {
      if (!this.droppedMacroEntries.includes(name)) {
        this.droppedMacroEntries.push(name);
        added.push(name);
      }
    }
    return added;
  }

  /** Scans the live zip for macro parts (sorted names, [] when none). */
  private listLiveMacroParts(): string[] {
    const names: string[] = [];
    for (const entry of this.zip.getEntries()) {
      if (!entry.isDirectory) names.push(entry.entryName);
    }
    return findMacroPartNames(names, (n) => {
      try {
        const e = this.zip.getEntry(n);
        return e ? e.getData().toString('utf8') : null;
      } catch {
        return null;
      }
    });
  }

  /**
   * Enforces the instance macro disposition against the live package.
   * Refuse + parts present throws `E_VALIDATION` naming the parts (zero
   * bytes change); allow records them; strip removes them. No-op when the
   * package carries no active content, so clean documents behave exactly as
   * before (byte-identical).
   */
  private enforceMacroGate(verb: 'open' | 'save'): void {
    const parts = this.listLiveMacroParts();
    if (parts.length === 0) {
      this.macroPartNames = [];
      return;
    }
    if (this.macroMode === 'allow') {
      this.macroPartNames = parts;
      return;
    }
    if (this.macroMode === 'strip') {
      this.purgeMacroParts();
      this.macroPartNames = [];
      return;
    }
    throw macroRefusalError(parts, verb);
  }

  /**
   * Applies an explicit macro choice to this parser (open/save option
   * surface). Both flags together throw. Allow records macro parts for
   * byte-identical round-trips; strip removes them now. Returns the entry
   * names removed by this call ([] for allow / clean packages).
   */
  public applyMacroChoice(opts: DocxParserMacroOptions, verb: 'open' | 'save' = 'save'): string[] {
    if (opts.allowMacros === true && opts.stripMacros === true) throw macroChoiceError();
    if (opts.allowMacros === true) this.macroMode = 'allow';
    else if (opts.stripMacros === true) this.macroMode = 'strip';
    const before = new Set(this.droppedMacroEntries);
    this.enforceMacroGate(verb);
    return this.droppedMacroEntries.filter((n) => !before.has(n)).sort();
  }

  /** Macro parts present in the live package (sorted; [] after a strip). */
  public getMacroParts(): string[] {
    return [...this.macroPartNames].sort();
  }

  /**
   * Macro entries removed by strip dispositions so far (sorted). Additive:
   * entries are only appended, so load-time strips stay visible after save.
   */
  public getDroppedMacroEntries(): string[] {
    return [...this.droppedMacroEntries].sort();
  }

  /**
   * R-10 accounting accessor: sorted names dropped at ingress so far
   * (length is the drop count). Additive: entries are only appended, never
   * removed or reset, so pre-batch drops stay visible after save. Clean
   * documents report []. The batch-result count derives from this list;
   * engine-side result wiring lives outside this file.
   */
  public getDroppedRogueEntries(): string[] {
    return [...this.droppedRogueEntries].sort();
  }

  /**
   * BX-03 route-around fix (D1 follow-up): bare rezip() is the production save
   * path (document-manager.ts:91 createNewDocument, :155 saveAsDocument,
   * :236 commitTransaction, :259 updateNode, :354 undoLastAction, :421
   * redoLastAction — all call rezip() with no AST), while syncNumberingToZip
   * previously ran only when an explicit AST was passed. List definitions
   * minted in-memory by NumberingManipulator.getOrCreateList therefore survived
   * rezip(ast) in tests but were silently dropped on every prod save.
   *
   * Fix within parser scope (cannot touch document-manager/operations):
   * getAST() caches the returned AST object reference here. The AST is mutated
   * in place (NumberingManipulator writes into ast.numbering maps), so the
   * cached reference observes later list.create defs without any caller change.
   * Bare rezip() falls back to this cached AST for NUMBERING ONLY (part + its
   * single rel + single content-type override). Media/relationships are NOT
   * synced from the stale cache — those merges are additive-only and would
   * resurrect deleted media/rels if replayed from a stale snapshot.
   * Cleared on reloadDocumentXml/restorePackageSnapshot (zip numbering changed
   * underneath; next getAST() repopulates). Single reference, overwritten on
   * each getAST(), so no unbounded growth.
   */
  private lastAstForNumbering: DocumentAST | null = null;

  /**
   * Allowlist-normalizer log from the most recent rezip() (empty when the
   * package was already canonical — clean saves stay byte-identical).
   * Replaced on every rezip; auxiliary part entries carry a `name: ` prefix.
   * Read-only snapshot for the future envelope/CLI display slice.
   */
  public lastNormalizations: string[] = [];
  /** The duplicate-paraId renumbering the last save applied (empty when none). */
  public lastParaIdRenumbering: string[] = [];

  /** Test hook: forget the cached AST (forces bare rezip to preserve zip as-is). */
  public clearCachedNumberingAst(): void {
    this.lastAstForNumbering = null;
  }

  /** Test hook: whether a cached AST is available for bare-rezip numbering sync. */
  public hasCachedNumberingAst(): boolean {
    return this.lastAstForNumbering !== null;
  }

  /**
   * D1R2-3 (rollback-divergence hook): re-points the bare-rezip numbering
   * cache at a caller-owned AST object (normally the OperationEngine's
   * this.ast after it rewinds in place).
   *
   * WHY AN ENGINE-SIDE LINE IS REQUIRED (exact spec, engine file untouched):
   * OperationEngine.restoreAfterFailedBatch (operation-engine.ts:182-193)
   * calls parser.restorePackageSnapshot() (which MUST clear this cache — the
   * zip was rewound underneath it) and then parser.getAST(), whose fresh
   * object becomes the new cache. The engine, however, keeps mutating its OWN
   * this.ast object (sections spliced + maps re-keyed IN PLACE, identity
   * preserved). From that point the parser cache (fresh) and the engine AST
   * (this.ast) are DIFFERENT objects: numbering defs minted via
   * NumberingManipulator(engineAst) after any further getAST() are invisible
   * to bare rezip(), which reads only the cache. No parser-side read can
   * distinguish "engine's live object" from any other stale island, and making
   * getAST() always return one stable object would turn the engine's own
   * rewind (splice-into-self + delete-then-assign maps onto themselves) into a
   * map wipe — so the fix must come from the engine side. EXACT SPEC (one
   * line, appended at the end of restoreAfterFailedBatch's parser-attached
   * branch, after `this.ast.nextChangeId = fresh.nextChangeId;`):
   *
   *   this.parser.adoptAstForNumbering(this.ast);
   *
   * Post-adopt, bare rezip() follows the engine's object again. Safe to call
   * redundantly (idempotent pointer swap, no copies). Never call with a stale
   * snapshot: adopting an island whose numbering was rolled back would replay
   * discarded defs on the next bare save.
   */
  public adoptAstForNumbering(ast: DocumentAST): void {
    this.lastAstForNumbering = ast;
  }

  public invalidateMediaCache(): void { this.mediaCache = null; }

  /**
   * G2-6 nodePages perf: AST revision + cached embedded map.
   * getStructuralSummary() is broadcast up to 3x per op (document-manager +
   * electron IPC + batch progress), and the embedded nodePages pass is
   * O(N·words) word-splitting. Cache it by revision/identity and recompute
   * only when nodes actually change. Revision bumps on every mutator below;
   * the cache key additionally carries a cheap ids+lengths fingerprint so a
   * missed bump can never serve a stale map (correctness over speed).
   */
  private _nodePagesRevision = 0;
  private _nodePagesCache: {
    rev: number;
    sectPr: string;
    nodeCount: number;
    fingerprint: string;
    nodePages: Record<string, number>;
    totalPages: number;
    linesPerPage: number;
  } | null = null;
  private _nodePagesComputes = 0;
  private _nodePagesCacheHits = 0;
  private _bumpNodePagesRevision(): void {
    try {
      this._nodePagesRevision += 1;
    } catch { /* ignore */ }
  }
  /** Current AST revision for nodePages cache invalidation (monotonic). */
  public getNodePagesRevision(): number {
    return this._nodePagesRevision;
  }
  /** Cache telemetry for tests: recomputes vs cheap hits. */
  public getNodePagesCacheStats(): { computes: number; hits: number; revision: number; cached: boolean } {
    return {
      computes: this._nodePagesComputes,
      hits: this._nodePagesCacheHits,
      revision: this._nodePagesRevision,
      cached: this._nodePagesCache !== null,
    };
  }
  /** Test hook: clear the embedded-map cache without bumping revision. */
  public clearNodePagesCache(): void {
    this._nodePagesCache = null;
  }

  /**
   * Opens a document from its bytes or from a file path. It throws when the input is not a valid .docx package. A package that holds macros is refused
   * unless `opts` sets `allowMacros` (keep them) or `stripMacros` (remove them).
   *
   * @public
   */
  constructor(input: Buffer | string, opts?: DocxParserMacroOptions) {
    let buffer: Buffer;
    if (typeof input === 'string') {
      buffer = readDocxFileBuffer(input);
    } else {
      buffer = input;
    }
    // We load entirely in memory, which intrinsically prevents Zip Slip path traversal 
    // to the local disk during extraction.
    try {
      this.zip = new AdmZip(buffer);
    } catch (err) {
      throw invalidPackageError(err);
    }
    checkZipBombCeilings(this.zip, { sourceCompressedBytes: buffer.length });
    // R-10: drop rogue entries at parse ingress (after the bomb ceiling, so
    // hostile sizes still count fail-closed) before any part is read.
    this.purgeRogueZipEntries();
    // Macro/active-content gate at open ingress: an explicit choice preserves
    // (allow) or removes (strip) macro parts; default refuses with
    // E_VALIDATION naming the parts before any part is read.
    if (opts?.allowMacros === true && opts?.stripMacros === true) throw macroChoiceError();
    if (opts?.allowMacros === true) this.macroMode = 'allow';
    else if (opts?.stripMacros === true) this.macroMode = 'strip';
    this.enforceMacroGate('open');
    // H2 open-ingress sweep over every stored XML/rels part (classic DTD +
    // XXE-adjacent XInclude/XSLT/stylesheet-PI). document.xml/styles.xml are
    // re-asserted below with part-specific context; the sweep guarantees an
    // auxiliary part (header, theme, chart, ...) cannot smuggle a vector past
    // open into downstream LibreOffice renders. Well-formed OOXML never
    // carries these shapes, so legit packages pass untouched.
    for (const entry of this.zip.getEntries()) {
      const name = entry.entryName;
      if (isRogueZipEntry(name) || isBlockedExecutableEntry(name)) continue;
      if (name.endsWith('.xml') || name.endsWith('.rels')) {
        const text = decodeXmlPart(readPartData(entry, name));
        assertNoXxe(text, name);
        assertNoXxeAdjacent(text, name);
      }
    }
    this.packageSigned = this.zip.getEntries().some((e) => /^_xmlsignatures\//i.test(e.entryName));
    this.canonicalisedParts = canonicalisePackageParts(this.zip);
    this.parser = new DOMParser({
      errorHandler: {
        warning: (w) => { throw invalidXmlError(w) },
        error: (e) => { throw invalidXmlError(e) },
        fatalError: (f) => { throw invalidXmlError(f) }
      }
    });
    this.serializer = new XMLSerializer();
    
    const entry = this.zip.getEntry('word/document.xml');
    if (!entry) throw toError('E_VALIDATION', 'Invalid DOCX: missing word/document.xml', 're-export the file from Word (or pick a valid .docx) and retry');
    // Without [Content_Types].xml no part has a type and Word does not open the file. Refuse it here, like a
    // missing main part, rather than edit and save it still broken. `astra validate` does not come through
    // here and keeps reporting the file as invalid.
    if (!this.zip.getEntry('[Content_Types].xml')) throw toError('E_VALIDATION', 'Invalid DOCX: missing [Content_Types].xml', 're-export the file from Word (or pick a valid .docx) and retry');

    const xmlStr = readPartData(entry, 'word/document.xml').toString('utf8');

    assertNoXxe(xmlStr, 'word/document.xml');
    assertNoXxeAdjacent(xmlStr, 'word/document.xml');

    // Security: Parse using xmldom safely. It prevents basic string injection because we manipulate AST.
    this.documentDom = this.parser.parseFromString(xmlStr, "text/xml");
    assertWordPrefix(this.documentDom);

    const stylesEntry = this.zip.getEntry('word/styles.xml');
    if (stylesEntry) {
      const stylesXml = readPartData(stylesEntry, 'word/styles.xml').toString('utf8');
      assertNoXxe(stylesXml, 'word/styles.xml');
      assertNoXxeAdjacent(stylesXml, 'word/styles.xml');
      this.stylesDom = this.parser.parseFromString(stylesXml, "text/xml");
    }
    this.collectAuthored();
    this.assignStableIds();
    this.rememberStoredState();
  }

  private collectAuthored(): void {
    collectAuthoredMarkup(this.documentDom, this.authoredMarkup);
    if (this.stylesDom) collectAuthoredMarkup(this.stylesDom, this.authoredMarkup);
    for (const entry of this.zip.getEntries()) {
      if (!/^word\/(header|footer)\d*\.xml$/.test(entry.entryName)) continue;
      const xml = entry.getData().toString('utf8');
      if (!/<w:(trPr|tcMar|tblCellMar)[\s>]/.test(xml)) continue;
      collectAuthoredMarkup(this.parser.parseFromString(xml, 'text/xml'), this.authoredMarkup);
    }
  }

  private static partFingerprint(data: Buffer): string {
    return `${data.length}:${crc32(data)}`;
  }

  /** True while a part holds exactly the bytes it had when last read or written. */
  private isStoredPart(name: string): boolean {
    const entry = this.zip.getEntry(name);
    return !!entry && this.storedParts.get(name) === DocxParser.partFingerprint(entry.getData());
  }

  private rememberStoredParts(): void {
    this.storedParts.clear();
    for (const entry of this.zip.getEntries()) {
      const name = entry.entryName;
      if (name.startsWith('word/') && name.endsWith('.xml')) this.storedParts.set(name, DocxParser.partFingerprint(entry.getData()));
    }
  }

  /** Takes the package and the DOMs as they stand as the state a save has nothing to add to. */
  private rememberStoredState(): void {
    this.rememberStoredParts();
    this.storedDoms = {
      document: declareIgnorableExtensions(withoutSessionIds(this.serializer.serializeToString(this.documentDom))),
      styles: this.stylesDom ? this.serializer.serializeToString(this.stylesDom) : null,
    };
  }

  public reloadDocumentXml(xmlStr: string): void {
    xmlStr = canonicaliseText(xmlStr, 'word/document.xml');
    assertNoXxe(xmlStr, 'word/document.xml');
    assertNoXxeAdjacent(xmlStr, 'word/document.xml');
    const newDoc = this.parser.parseFromString(xmlStr, "text/xml");
    const parserError = newDoc.getElementsByTagName('parsererror');
    if (parserError.length > 0) {
      throw new Error("XML Injection or Invalid XML detected in input.");
    }
    assertWordPrefix(newDoc);
    this.documentDom = newDoc;
    this.assignStableIds();
    this._bumpNodePagesRevision();
    // BX-03: zip content changed underneath the cached AST reference — drop it
    // so a later bare rezip() preserves the reloaded zip instead of replaying
    // stale in-memory numbering defs over it.
    this.lastAstForNumbering = null;
  }

  public createAtomicSnapshot(label: string = 'Snapshot', opts?: { nowMs?: number; seed?: string | number }): DocumentSnapshot {
    const xmlContent = this.readDocumentXml();
    const stylesXmlContent = this.stylesDom ? this.serializer.serializeToString(this.stylesDom) : null;
    const now = typeof opts?.nowMs === 'number' && Number.isFinite(opts.nowMs) ? opts.nowMs : parserNowMs();
    let randSuffix: number;
    if (opts?.seed !== undefined) {
      const s = String(opts.seed);
      let h = 2166136261;
      for (let i = 0; i < s.length; i++) {
        h ^= s.charCodeAt(i);
        h = Math.imul(h, 16777619);
      }
      randSuffix = Math.abs(h) % 10000;
    } else {
      randSuffix = Math.floor(parserRandomUnit() * 10000);
    }
    return {
      id: `snap_${now}_${randSuffix}`,
      timestamp: now,
      label,
      xmlContent,
      stylesXmlContent
    };
  }

  public restoreAtomicSnapshot(snapshot: DocumentSnapshot): void {
    this.reloadDocumentXml(snapshot.xmlContent);
    if (snapshot.stylesXmlContent && this.stylesDom) {
      assertNoXxe(snapshot.stylesXmlContent, 'word/styles.xml');
      assertNoXxeAdjacent(snapshot.stylesXmlContent, 'word/styles.xml');
      this.stylesDom = this.parser.parseFromString(snapshot.stylesXmlContent, "text/xml");
    }
  }

  /**
   * Captures a full package snapshot: a clone of every zip entry buffer.
   * Used by OperationEngine for transactional rollback of failed batches.
   */
  public capturePackageSnapshot(options?: { documentXml?: string }): Map<string, Buffer> {
    // R-10: batch ingress drops rogues at snapshot time so a pre-batch
    // snapshot can neither carry them forward nor resurrect them on rewind.
    this.purgeRogueZipEntries();
    // A save writes list definitions and relationships from the live model. They are part of the state to come back to, so they are
    // written here: a rewind reads the package again, and what only the model held would be lost.
    const ast = this.lastAstForNumbering;
    if (ast) {
      this.syncNumberingToZip(ast);
      this.syncNumberingRelAndContentTypeBare(ast);
      this.syncRelationshipsToZip(ast);
    }
    const snapshot = new Map<string, Buffer>();
    for (const entry of this.zip.getEntries()) {
      if (isRogueZipEntry(entry.entryName) || isBlockedExecutableEntry(entry.entryName)) {
        this.noteDroppedRogueEntry(entry.entryName);
        continue;
      }
      // Pictures and other binary parts are large and rarely written: their bytes are read once and shared by the snapshots.
      snapshot.set(entry.entryName, /\.(xml|rels)$/i.test(entry.entryName) ? Buffer.from(entry.getData()) : this.sharedBytes(entry));
    }
    // A-4: the live document DOM leads the zip bytes (mints + edits land in
    // the DOM; the zip is only flushed at rezip). Snapshot the live
    // serialization so rollback restores the exact pre-batch state instead
    // of reloading stale bytes and re-minting fresh w14:paraIds.
    // `documentXml` is a serialization the caller already made of this same DOM; passing it skips a second,
    // identical serialization (the costly part of a snapshot on a large document).
    try {
      snapshot.set('word/document.xml', Buffer.from(options?.documentXml ?? this.readDocumentXml(), 'utf8'));
    } catch { /* fall back to the zip bytes on serialization failure */ }
    // Styles are edited in their DOM too.
    if (this.stylesDom) {
      const styles = this.serializer.serializeToString(this.stylesDom);
      if (styles !== this.storedDoms.styles) snapshot.set('word/styles.xml', Buffer.from(styles, 'utf8'));
    }
    return snapshot;
  }

  /** The bytes of a part as they are now. Nothing changes a buffer in place, so one can serve every snapshot until the part is written. */
  private sharedBytes(entry: ReturnType<AdmZip['getEntries']>[number]): Buffer {
    const held = this.sharedEntryBytes.get(entry);
    if (held) return held;
    const bytes = Buffer.from(entry.getData());
    if (!this.watchedEntries.has(entry)) {
      this.watchedEntries.add(entry);
      const write = entry.setData.bind(entry);
      entry.setData = (value) => {
        this.sharedEntryBytes.delete(entry);
        write(value);
      };
    }
    this.sharedEntryBytes.set(entry, bytes);
    return bytes;
  }

  /** Relationship ids of every header and footer the document refers to right now. */
  public headerFooterReferenceIds(): Set<string> {
    return headerFooterRefIds(this.documentDom);
  }

  /**
   * Removes header and footer parts that an edit left unreferenced (a deleted
   * section break), so their text cannot leave inside the saved file. Only
   * parts in `referencedBefore` and no longer referenced are candidates.
   * Never throws: when anything looks unsafe it removes nothing. Also drops
   * the matching entries from `ast`, since rezip writes the AST's
   * relationships and media back into the package.
   */
  public pruneOrphanedHeaderFooters(ast: DocumentAST, referencedBefore: ReadonlySet<string>): PruneResult {
    const zip = this.zip;
    const result = pruneOrphanedHeaderFooters({
      parts: {
        names: () => zip.getEntries().map((entry) => entry.entryName),
        read: (name) => {
          const entry = zip.getEntry(name);
          return entry ? Buffer.from(entry.getData()) : null;
        },
        write: (name, data) => {
          if (zip.getEntry(name)) zip.updateFile(name, data);
          else zip.addFile(name, data);
        },
        remove: (name) => {
          const entry = zip.getEntry(name);
          if (entry) zip.deleteFile(entry);
        },
      },
      documentXml: () => this.readDocumentXml(),
      referencedNow: this.headerFooterReferenceIds(),
      referencedBefore,
      guard: (xml, name) => {
        assertNoXxe(xml, name);
        assertNoXxeAdjacent(xml, name);
      },
    });
    if (result.parts.length === 0) return result;
    // Null-safe on purpose: the package is already pruned, so this must not throw half way.
    for (const id of result.relationshipIds) if (ast.relationships) delete ast.relationships[id];
    for (const part of result.parts) {
      if (part.startsWith('word/media/')) {
        const base = part.slice(part.lastIndexOf('/') + 1);
        if (ast.mediaFiles) for (const key of [part, part.replace(/^word\//, ''), base]) delete ast.mediaFiles[key];
        continue;
      }
      const file = part.slice('word/'.length);
      const map = file.startsWith('header') ? ast.headers : ast.footers;
      if (!map) continue;
      const removed = map[file];
      for (const key of Object.keys(map)) {
        if (removed && map[key] === removed) delete map[key];
      }
      const field = file.startsWith('header') ? 'headerText' : 'footerText';
      if (removed?.text && ast.metadata?.[field] === removed.text) delete ast.metadata[field];
    }
    this.invalidateMediaCache();
    return result;
  }

  /**
   * The main document's relationships as they will be saved: the package file merged with the model
   * (the model leads: a relationship added by an operation reaches the file only at save).
   */
  private mainDocumentRelationships(ast: DocumentAST): Record<string, RelationshipView> {
    const out: Record<string, RelationshipView> = {};
    const raw = this.zip.getEntry('word/_rels/document.xml.rels');
    if (raw) {
      const doc = this.parser.parseFromString(raw.getData().toString('utf8'), 'text/xml');
      const list = relationshipElements(doc);
      for (let i = 0; i < list.length; i++) {
        const el = list[i] as Element;
        const id = el.getAttribute('Id');
        const type = el.getAttribute('Type');
        const target = el.getAttribute('Target');
        if (!id || !type || !target) continue;
        out[id] = { type, target, ...(el.getAttribute('TargetMode') === 'External' ? { targetMode: 'External' as const } : {}) };
      }
    }
    for (const [id, rel] of Object.entries(ast.relationships ?? {})) {
      if (rel?.type && rel?.target) out[id] = { type: rel.type, target: rel.target, ...(rel.targetMode === 'External' ? { targetMode: 'External' as const } : {}) };
    }
    return out;
  }

  /** Every prefixed attribute value in the live document (relationship ids among them). */
  private documentReferenceValues(): Set<string> {
    const values = new Set<string>();
    const walk = (node: Node): void => {
      if (node.nodeType !== 1) return;
      const el = node as Element;
      const attrs = el.attributes;
      for (let i = 0; i < attrs.length; i++) {
        const a = attrs[i];
        if (a.name.includes(':') && !a.name.startsWith('xmlns')) values.add(a.value);
      }
      for (let c = el.firstChild; c; c = c.nextSibling) walk(c);
    };
    if (this.documentDom.documentElement) walk(this.documentDom.documentElement);
    return values;
  }

  /**
   * Records which chart and image relationships exist and which the document uses, before an edit.
   * Undefined when the document has none (nothing to clean up, and no cost paid).
   */
  public drawingUseSnapshot(ast: DocumentAST): DrawingUseBefore | undefined {
    try {
      const rels = this.mainDocumentRelationships(ast);
      if (!Object.values(rels).some((r) => r.type.endsWith('/chart') || r.type.endsWith('/image'))) return undefined;
      return snapshotDrawingUse(rels, this.documentReferenceValues());
    } catch {
      return undefined;
    }
  }

  /**
   * Removes chart and image parts that the edit left unreachable (a deleted chart: its part, workbook, style
   * parts and relationship; a deleted picture: its file). Also drops them from `ast`, since rezip writes the
   * model's relationships and media back into the package. Never throws except when a failed apply could not
   * be restored: then the save must stop.
   */
  public pruneUnusedDrawingParts(ast: DocumentAST, before: DrawingUseBefore): DrawingPruneResult {
    const zip = this.zip;
    const result = pruneUnusedDrawingParts({
      parts: {
        names: () => zip.getEntries().map((entry) => entry.entryName),
        read: (name) => {
          const entry = zip.getEntry(name);
          return entry ? Buffer.from(entry.getData()) : null;
        },
        write: (name, data) => {
          if (zip.getEntry(name)) zip.updateFile(name, data);
          else zip.addFile(name, data);
        },
        remove: (name) => {
          const entry = zip.getEntry(name);
          if (entry) zip.deleteFile(entry);
        },
      },
      relationships: this.mainDocumentRelationships(ast),
      before,
      guard: (xml, name) => {
        assertNoXxe(xml, name);
        assertNoXxeAdjacent(xml, name);
      },
      documentReferences: () => this.documentReferenceValues(),
    });
    if (result.parts.length === 0 && result.relationshipIds.length === 0) return result;
    for (const id of result.relationshipIds) if (ast.relationships) delete ast.relationships[id];
    for (const part of result.parts) {
      if (!part.startsWith('word/media/') || !ast.mediaFiles) continue;
      const base = part.slice(part.lastIndexOf('/') + 1);
      for (const key of [part, part.replace(/^word\//, ''), base]) delete ast.mediaFiles[key];
    }
    this.invalidateMediaCache();
    return result;
  }

  /**
   * Restores the package to a previously captured snapshot: every entry is
   * restored (entries added after the snapshot are removed), then documentDom
   * and stylesDom are reloaded and stable IDs re-assigned. The restored package is exactly the snapshot;
   * only a restore that mixes a pre-0.4.2 commit with live parts passes `registerCoreProperties`.
   */
  public restorePackageSnapshot(snapshot: Map<string, Buffer>, options?: RestoreOptions): void {
    snapshot = canonicaliseSnapshot(snapshot);
    // Remove entries added since the snapshot
    for (const entry of [...this.zip.getEntries()]) {
      if (!snapshot.has(entry.entryName)) {
        this.zip.deleteFile(entry);
      }
    }
    // Restore / add captured entries (R-10: rogue names in an incoming
    // snapshot are dropped+counted, never written back into the package).
    for (const [entryName, data] of snapshot) {
      if (isRogueZipEntry(entryName) || isBlockedExecutableEntry(entryName)) {
        this.noteDroppedRogueEntry(entryName);
        const live = this.zip.getEntry(entryName);
        if (live) {
          try {
            this.zip.deleteFile(live);
          } catch { /* best-effort */ }
        }
        continue;
      }
      const buffer = Buffer.from(data);
      const liveEntry = this.zip.getEntry(entryName);
      if (liveEntry) {
        // An entry whose bytes already match keeps its stored stream: updateFile would recompress
        // it, and the new deflate stream can differ from the one the producer of the file wrote.
        let unchanged = false;
        try {
          // Sizes first: a differing size needs no inflate, and the guarded read enforces the part-size caps.
          unchanged =
            !liveEntry.isDirectory &&
            liveEntry.header.size === buffer.length &&
            readPartData(liveEntry, entryName).equals(buffer);
        } catch {
          unchanged = false;
        }
        if (!unchanged) this.zip.updateFile(entryName, buffer);
      } else {
        this.zip.addFile(entryName, buffer);
      }
    }

    // Reload document DOM via the existing guarded reload path
    const docEntry = this.zip.getEntry('word/document.xml');
    if (!docEntry) throw toError('E_VALIDATION', 'Invalid DOCX: missing word/document.xml', 're-export the file from Word (or pick a valid .docx) and retry');
    const xmlStr = readPartData(docEntry, 'word/document.xml').toString('utf8');
    assertNoXxe(xmlStr, 'word/document.xml');
    assertNoXxeAdjacent(xmlStr, 'word/document.xml');
    const newDoc = this.parser.parseFromString(xmlStr, 'text/xml');
    const parserError = newDoc.getElementsByTagName('parsererror');
    if (parserError.length > 0) {
      throw new Error('XML Injection or Invalid XML detected in input.');
    }
    this.documentDom = newDoc;

    // Reload styles DOM with the same XXE guards as the constructor
    const stylesEntry = this.zip.getEntry('word/styles.xml');
    if (stylesEntry) {
      const stylesXml = readPartData(stylesEntry, 'word/styles.xml').toString('utf8');
      assertNoXxe(stylesXml, 'word/styles.xml');
      assertNoXxeAdjacent(stylesXml, 'word/styles.xml');
      this.stylesDom = this.parser.parseFromString(stylesXml, 'text/xml');
    } else {
      this.stylesDom = null;
    }

    // A snapshot from before complete snapshots (0.4.1 and older) did not record docProps/core.xml, so a
    // restored [Content_Types].xml or _rels/.rels can lack the entries for the core part that is still here.
    if (options?.registerCoreProperties) registerExistingCorePropertiesPart(this.getZipAdapter());

    this.invalidateMediaCache();
    this.assignStableIds();
    this._bumpNodePagesRevision();
    // BX-03: same invalidation as reloadDocumentXml — the zip numbering part
    // may have been rewound; the cached AST reference is now stale.
    this.lastAstForNumbering = null;
    if (options?.asSaved) {
      this.collectAuthored();
      this.rememberStoredState();
    }
  }

  /**
   * An operation that names a new block itself owns that id, also when the parser had derived it for a table that is gone.
   *
   * @internal
   */
  public claimId(id: string): void {
    this.derivedTableIds.delete(id);
  }

  private freeTableId(paraId: string): string {
    let id = `t_${paraId}`;
    for (let n = 1; this.nodeMap.has(id); n++) id = `t_${paraId}_dup${n > 1 ? n : ''}`;
    this.derivedTableIds.add(id);
    return id;
  }

  /**
   * Renames each table whose first cell now starts with another paragraph (a row or column was removed or put before it), to the id a
   * reopened file gives it. Returns what each old id is now.
   *
   * @internal
   */
  public renameMovedTables(): Record<string, string> {
    const moved: Array<{ from: string; element: Element; paraId: string }> = [];
    for (const [id, element] of this.nodeMap) {
      if (element.tagName !== 'w:tbl' || !this.derivedTableIds.has(id) || !element.parentNode) continue;
      const named = namingParagraph(element);
      if (!named) continue;
      if (!isValidParaId(named.getAttribute('w14:paraId'))) stampWordIds(this.documentDom);
      const paraId = named.getAttribute('w14:paraId')!;
      if (id !== `t_${paraId}` && !id.startsWith(`t_${paraId}_dup`)) moved.push({ from: id, element, paraId });
    }
    // All old names are given up before any new one is taken: two tables can trade their first cells.
    const scoped = new Set(moved.filter(({ from }) => this.cellScopedIds.delete(from)).map(({ from }) => from));
    for (const { from } of moved) {
      this.nodeMap.delete(from);
      this.derivedTableIds.delete(from);
    }
    const renamed: Record<string, string> = {};
    for (const { from, element, paraId } of moved) {
      const to = this.freeTableId(paraId);
      element.setAttribute('data-astra-id', to);
      this.nodeMap.set(to, element);
      if (scoped.has(from)) this.cellScopedIds.add(to);
      renamed[from] = to;
    }
    return renamed;
  }

  private assignStableIds() {
    this.nodeMap.clear();
    this.cellScopedIds.clear();
    this.derivedTableIds.clear();
    const body = this.documentDom.getElementsByTagName('w:body')[0];
    if (!body) return;


    // A-4: pre-scan valid native paraIds so minted ids never collide.
    const usedParaIds = new Set<string>();
    const allParas = this.documentDom.getElementsByTagName('w:p');
    for (let i = 0; i < allParas.length; i++) {
      const v = (allParas[i] as unknown as Element).getAttribute?.('w14:paraId');
      if (v && isValidParaId(v)) usedParaIds.add(v.toUpperCase());
    }
    for (const row of Array.from(this.documentDom.getElementsByTagName('w:tr'))) {
      const v = row.getAttribute('w14:paraId');
      if (v && isValidParaId(v)) usedParaIds.add(v.toUpperCase());
    }
    let mintedParaId = false;
    let mintSeq = 0;
    const mintParaId = (node: Element): string => {
      let id: string;
      let attempt = 0;
      const text = node.textContent || '';
      const seed = `load_p_${++mintSeq}_${text}`;
      do {
        id = generateValidParaId(seed, attempt);
        attempt++;
      } while (usedParaIds.has(id));
      usedParaIds.add(id);
      // setAttributeNS (not setAttribute): a namespace-less 'w14:paraId'
      // makes xmldom re-declare xmlns:w14 on every w:p at save time,
      // breaking byte-level checksum stability across save/reload.
      node.setAttributeNS(W14_NS, 'w14:paraId', id);
      mintedParaId = true;
      return id;
    };

    const registerPara = (node: Element, cellScoped = false) => {
      // A-4: reuse MS Word's native paraId when present and valid (Word 2013+);
      // otherwise mint a valid w14:paraId (ST_LongHexNumber, high bit clear) so
      // the id survives save/reopen cycles instead of positional p_NNN churn.
      // NOTE: paraId is an attribute of w:p itself (CT_P), not a w:pPr child.
      let id = node.getAttribute('w14:paraId');
      if (!id || !isValidParaId(id)) {
        id = mintParaId(node);
      } else if (this.nodeMap.has(id)) {
        // Duplicate w14:paraId — generate a fresh id instead of overwriting the map entry
        let candidate = `${id}_dup`;
        let n = 2;
        while (this.nodeMap.has(candidate)) {
          candidate = `${id}_dup${n}`;
          n++;
        }
        id = candidate;
      }

      node.setAttribute('data-astra-id', id);
      this.nodeMap.set(id, node);
      if (cellScoped) this.cellScopedIds.add(id);
    };

    // A table is named by the paragraph id of its first cell, so its id does not move when tables are added or removed above it.
    const registerTable = (node: Element, cellScoped = false) => {
      const named = namingParagraph(node);
      let paraId = named?.getAttribute('w14:paraId');
      if (named && (!paraId || !isValidParaId(paraId))) paraId = mintParaId(named);
      const id = this.freeTableId(paraId ?? 'EMPTY');
      node.setAttribute('data-astra-id', id);
      this.nodeMap.set(id, node);
      if (cellScoped) this.cellScopedIds.add(id);
    };

    // Identity recursion: every w:p inside w:tr/w:tc gets the same stable
    // identity as a body paragraph (native w14:paraId reuse or minted id
    // from the shared pool — collisions with the body map are impossible
    // by construction). Nested tables register cell-scoped (the same t_ ids,
    // not listed with the body tables) and recurse. Cell-scoped ids are flagged
    // so root-level consumers skip them while direct lookups
    // (getNode/readNode/updateNode) resolve them.
    const registerTableCellContent = (tbl: Element): void => {
      for (const tr of tableRows(tbl)) {
        for (const tc of rowCells(tr)) {
          for (let i = 0; i < tc.childNodes.length; i++) {
            const child = tc.childNodes[i] as Element;
            if (child.nodeType !== 1) continue;
            if (child.tagName === 'w:p') {
              registerPara(child, true);
            } else if (child.tagName === 'w:tbl') {
              registerTable(child, true);
              registerTableCellContent(child);
            } else if (child.tagName === 'w:sdt') {
              for (let j = 0; j < child.childNodes.length; j++) {
                const sdtChild = child.childNodes[j] as Element;
                if (sdtChild.nodeType === 1 && sdtChild.tagName === 'w:sdtContent') {
                  for (let k = 0; k < sdtChild.childNodes.length; k++) {
                    const inner = sdtChild.childNodes[k] as Element;
                    if (inner.nodeType !== 1) continue;
                    if (inner.tagName === 'w:p') registerPara(inner, true);
                    else if (inner.tagName === 'w:tbl') {
                      registerTable(inner, true);
                      registerTableCellContent(inner);
                    }
                  }
                }
              }
            }
          }
        }
      }
    };

    const processContainer = (container: Element) => {
      for (let i = 0; i < container.childNodes.length; i++) {
        const node = container.childNodes[i] as Element;
        if (node.nodeType !== 1 /* ELEMENT_NODE */) continue;

        if (node.tagName === 'w:p') {
          registerPara(node);
        } else if (node.tagName === 'w:tbl') {
          registerTable(node);
          registerTableCellContent(node);
        } else if (node.tagName === 'w:sdt') {
          // Recurse into structured-document-tag content so paragraphs/tables
          // wrapped in w:sdt > w:sdtContent are addressable instead of skipped.
          for (let j = 0; j < node.childNodes.length; j++) {
            const sdtChild = node.childNodes[j] as Element;
            if (sdtChild.nodeType === 1 && sdtChild.tagName === 'w:sdtContent') {
              processContainer(sdtChild);
            }
          }
        }
      }
    };

    processContainer(body);
    stampWordIds(this.documentDom);

    // A-4: a minted w14:paraId needs its namespace declared on the root,
    // otherwise the saved part carries an undeclared prefix.
    if (mintedParaId) {
      const root = this.documentDom.documentElement;
      if (root && !root.hasAttribute('xmlns:w14')) {
        root.setAttributeNS(XMLNS_NS, 'xmlns:w14', W14_NS);
      }
    }
  }

  /**
   * A-4: mints a w14:paraId not present anywhere in the live document.
   * Used for inserted w:p roots (load-time minting uses assignStableIds'
   * pre-scanned set instead to stay O(n)). Unseeded fallback is
   * deterministic (content-counter seed) when reproducible, random only
   * when opted out.
   */
  private generateUniqueParaId(seed?: string): string {
    const used = new Set<string>();
    const allParas = this.documentDom.getElementsByTagName('w:p');
    for (let i = 0; i < allParas.length; i++) {
      const v = (allParas[i] as unknown as Element).getAttribute?.('w14:paraId');
      if (v && isValidParaId(v)) used.add(v.toUpperCase());
    }
    let id: string;
    let attempt = 0;
    let fallbackSeed: string | null = null;
    do {
      if (seed) id = generateValidParaId(seed, attempt);
      else if (resolveReproducibleMode(undefined)) {
        // Only an unseeded call needs it; the text length of the whole document is not free.
        fallbackSeed ??= `parser-fallback:${allParas.length}:${this.documentDom.documentElement?.textContent?.length ?? 0}`;
        id = generateValidParaId(fallbackSeed, attempt);
      } else id = generateValidParaId();
      attempt++;
    } while (used.has(id));
    return id;
  }

  /** The highest picture or drawing id that a header or footer uses. The ids are one space for the whole document. */
  public highestHeaderFooterDrawingId(): number {
    let highest = 0;
    for (const entry of this.zip.getEntries()) {
      if (!/^word\/(header|footer)\d*\.xml$/.test(entry.entryName)) continue;
      for (const m of entry.getData().toString('utf8').matchAll(/<(?:wp:docPr|pic:cNvPr)\b[^>]*?\bid="(\d+)"/g)) highest = Math.max(highest, Number(m[1]));
    }
    return highest;
  }

  public getDocumentDom(): Document {
    return this.documentDom;
  }
  public getDom(): Document {
    return this.documentDom;
  }

  /**
   * What is around the body: whether there are tracked changes, the styles XML, the headers and footers, and the charts.
   *
   * @public
   */
  public getStructuralSummary(): StructuralSummary {
    const summary: StructuralSummary = {
      hasTrackedChanges: false,
      stylesXml: this.stylesDom ? this.serializer.serializeToString(this.stylesDom) : null,
      headers: [],
      footers: [],
      charts: [],
      relationships: {},
      nodes: []
    };

    // Extract relationships
    const relsEntry = this.zip.getEntry('word/_rels/document.xml.rels');
    if (relsEntry) {
      const relsXml = relsEntry.getData().toString('utf8');
      assertNoXxe(relsXml, 'word/_rels/document.xml.rels');
      assertNoXxeAdjacent(relsXml, 'word/_rels/document.xml.rels');
      try {
        const relsDoc = this.parser.parseFromString(relsXml, 'text/xml');
        const relNodes = relationshipElements(relsDoc);
        for (let i = 0; i < relNodes.length; i++) {
          const rel = relNodes[i];
          const rId = rel.getAttribute('Id');
          if (rId) {
            summary.relationships![rId] = {
              type: rel.getAttribute('Type') || '',
              target: rel.getAttribute('Target') || ''
            };
          }
        }
      } catch (e) {
        if (e instanceof Error && (/XXE|DTD|E_VALIDATION/.test(e.message))) throw e;
        // Ignore rels parse error
      }
    }

    // Extract media files lazily into mediaCache
    if (!this.mediaCache) {
      this.mediaCache = {};
      for (const entry of this.zip.getEntries()) {
        // R-10: rogue bytes never enter the media cache (no read, counted).
        if (isRogueZipEntry(entry.entryName) || isBlockedExecutableEntry(entry.entryName)) {
          this.noteDroppedRogueEntry(entry.entryName);
          continue;
        }
        if (entry.entryName.startsWith('word/media/') && !entry.isDirectory) {
          const data = entry.getData();
          const mimeType = getMimeType(entry.entryName);
          const base64Data = data.toString('base64');
          const base64 = `data:${mimeType};base64,${base64Data}`;
          const item = { base64, mimeType };
          this.mediaCache[entry.entryName] = item;
          this.mediaCache[path.basename(entry.entryName)] = item;
          this.mediaCache[entry.entryName.replace(/^word\//, '')] = item;
        }
      }
    }
    summary.mediaFiles = { ...this.mediaCache };

    // Extract headers, footers, and charts from zip entries
    // ST-09: key headers/footers by sectPr reference type (first/even/default)
    // instead of hardcoding 'default'. Falls back to 'default' when no sectPr
    // reference matches (legacy docs without section refs).
    const headerRefTypes = new Map<string, string>();
    const footerRefTypes = new Map<string, string>();
    try {
      const bodyEl = this.documentDom.getElementsByTagName('w:body')[0];
      const sectPrEls = listFileSections(bodyEl).flatMap((fileSection) => (fileSection.sectPr ? [fileSection.sectPr] : []));
      const relsForType = (kind: 'header' | 'footer'): Map<string, string> => {
        const m = new Map<string, string>();
        const tag = kind === 'header' ? 'w:headerReference' : 'w:footerReference';
        // Every section's references, first section first; a part keeps the type of the first section that uses it.
        for (const sectPrEl of sectPrEls) {
          const refs = sectPrEl.getElementsByTagName(tag);
          for (let i = 0; i < refs.length; i++) {
            const rId = refs[i].getAttribute('r:id') || '';
            const t = (refs[i].getAttribute('w:type') || 'default').toLowerCase();
            if (rId && !m.has(rId)) m.set(rId, t === 'first' || t === 'even' ? t : 'default');
          }
        }
        return m;
      };
      // Build target→type via relationships (target like header1.xml).
      const relsEntryForTypes = this.zip.getEntry('word/_rels/document.xml.rels');
      const relTargetById = new Map<string, string>();
      if (relsEntryForTypes) {
        const relsRawForTypes = relsEntryForTypes.getData().toString('utf8');
        assertNoXxe(relsRawForTypes, 'word/_rels/document.xml.rels');
        assertNoXxeAdjacent(relsRawForTypes, 'word/_rels/document.xml.rels');
        try {
          const relsDoc = this.parser.parseFromString(relsRawForTypes, 'text/xml');
          const relNodes = relationshipElements(relsDoc);
          for (let i = 0; i < relNodes.length; i++) {
            const id = relNodes[i].getAttribute('Id') || '';
            const tgt = relNodes[i].getAttribute('Target') || '';
            if (id) relTargetById.set(id, tgt);
          }
        } catch (e) {
          if (e instanceof Error && (/XXE|DTD|E_VALIDATION/.test(e.message))) throw e;
          /* ignore */
        }
      }
      const hRefs = relsForType('header');
      const fRefs = relsForType('footer');
      for (const [rId, t] of hRefs) {
        const tgt = relTargetById.get(rId) || '';
        const base = tgt.split('/').pop() || tgt;
        if (base) headerRefTypes.set(base.toLowerCase(), t);
        if (tgt) headerRefTypes.set(tgt.toLowerCase(), t);
      }
      for (const [rId, t] of fRefs) {
        const tgt = relTargetById.get(rId) || '';
        const base = tgt.split('/').pop() || tgt;
        if (base) footerRefTypes.set(base.toLowerCase(), t);
        if (tgt) footerRefTypes.set(tgt.toLowerCase(), t);
      }
    } catch { /* ignore — fallback to default below */ }
    for (const entry of this.zip.getEntries()) {
      if (/^word\/(header\d+\.xml)$/i.test(entry.entryName)) {
        const base = entry.entryName.split('/').pop()!.toLowerCase();
        const headerXml = entry.getData().toString('utf8');
        assertNoXxe(headerXml, entry.entryName);
        assertNoXxeAdjacent(headerXml, entry.entryName);
        summary.headers!.push({
          id: entry.entryName,
          type: headerRefTypes.get(base) || headerRefTypes.get(entry.entryName.toLowerCase()) || 'default',
          xml: headerXml
        });
      } else if (/^word\/(footer\d+\.xml)$/i.test(entry.entryName)) {
        const base = entry.entryName.split('/').pop()!.toLowerCase();
        const footerXml = entry.getData().toString('utf8');
        assertNoXxe(footerXml, entry.entryName);
        assertNoXxeAdjacent(footerXml, entry.entryName);
        summary.footers!.push({
          id: entry.entryName,
          type: footerRefTypes.get(base) || footerRefTypes.get(entry.entryName.toLowerCase()) || 'default',
          xml: footerXml
        });
      } else if (/^word\/charts\/(chart\d+\.xml)$/i.test(entry.entryName)) {
        const chartXml = entry.getData().toString('utf8');
        assertNoXxe(chartXml, entry.entryName);
        assertNoXxeAdjacent(chartXml, entry.entryName);
        summary.charts!.push({
          id: entry.entryName,
          xml: chartXml
        });
      }
    }

    // ST-04/ST-05: minimally plumb theme1.xml + numbering.xml for renderer fidelity.
    // Both hit the central guard like rels do: an XXE throw propagates instead
    // of being swallowed into a silent null (fail-closed, never cleaned-quietly).
    try {
      const themeEntry = this.zip.getEntry('word/theme/theme1.xml') || this.zip.getEntry('word/theme/theme2.xml');
      const themeXml = themeEntry ? themeEntry.getData().toString('utf8') : null;
      if (themeEntry && themeXml) { assertNoXxe(themeXml, themeEntry.entryName); assertNoXxeAdjacent(themeXml, themeEntry.entryName); }
      summary.themeXml = themeXml;
    } catch (err: unknown) {
      if (err instanceof Error && (/XXE|DTD|E_VALIDATION/.test(err.message))) throw err;
      summary.themeXml = null;
    }
    try {
      const numEntry = this.zip.getEntry('word/numbering.xml');
      const numberingXml = numEntry ? numEntry.getData().toString('utf8') : null;
      if (numberingXml) { assertNoXxe(numberingXml, 'word/numbering.xml'); assertNoXxeAdjacent(numberingXml, 'word/numbering.xml'); }
      summary.numberingXml = numberingXml;
    } catch (err: unknown) {
      if (err instanceof Error && (/XXE|DTD|E_VALIDATION/.test(err.message))) throw err;
      summary.numberingXml = null;
    }

    // Extract pageSetup from body sectPr
    const body = this.documentDom.getElementsByTagName('w:body')[0];
    const sectPr = listFileSections(body)[0].sectPr;
    if (sectPr) {
      const sectPrXml = this.serializer.serializeToString(sectPr);
      summary.pageSetup = {
        rawXml: sectPrXml
      };
      // ST-09 G1b: plumb parity flags from the same sectPr (w:titlePg,
      // w:evenAndOddHeaders gate first/even use; never even-on-odd).
      try {
        summary.sectPrFlags = {
          titlePg: /<w:titlePg(?:\s[^>]*)?(?:\/>|>)/i.test(sectPrXml),
          evenAndOddHeaders: settingsFlag(this.getZipAdapter().readTextOrNull(SETTINGS_PART), 'w:evenAndOddHeaders')
        };
      } catch { summary.sectPrFlags = { titlePg: false, evenAndOddHeaders: false }; }
    } else {
      try { summary.sectPrFlags = { titlePg: false, evenAndOddHeaders: false }; } catch { /* ignore */ }
    }

    this.nodeMap.forEach((node, id) => {
      // Identity recursion: cell-scoped ids stay out of the root summary —
      // table text is already surfaced via the table node itself.
      if (this.cellScopedIds.has(id)) return;
      const rawXml = this.serializer.serializeToString(node);
      
      // Extract text
      const text = visibleText(node);

      // Check if heading
      let isHeading = false;
      let headingLevel: number | undefined = undefined;
      // Only a paragraph's own style counts (see ownParagraphStyleId).
      const ownLevel = headingLevelOfStyleId(ownParagraphStyleId(node));
      if (ownLevel !== null) {
        isHeading = true;
        headingLevel = ownLevel;
      }

      const hasTrackedChanges = nodeHasTrackedChanges(node);
      if (hasTrackedChanges) summary.hasTrackedChanges = true;

      let type: StructuralSummary['nodes'][number]['type'] = node.tagName === 'w:p' ? 'paragraph' : 'table';
      let preview = text.substring(0, 65) + (text.length > 65 ? '...' : '');
      let metadata: TableMetadata | undefined = undefined;

      if (node.tagName === 'w:tbl') {
        const trs = tableRows(node);
        const rows = trs.length;
        const firstTrTcs = trs[0] ? rowCells(trs[0]) : null;
        const cols = readTableGrid(node).columns || 2;
        preview = `Table [${rows}x${cols}]`;

        const headers: string[] = [];
        if (firstTrTcs) {
          for (let c = 0; c < firstTrTcs.length; c++) {
            const tc = firstTrTcs[c];
            headers.push(textWithMath(tc).trim());
          }
        }

        // Check internal OOXML captions/titles in tblPr
        let caption: string | undefined = undefined;
        const tblPr = node.getElementsByTagName('w:tblPr')[0];
        if (tblPr) {
          const tblCaptionEl = tblPr.getElementsByTagName('w:tblCaption')[0];
          const tblTitleEl = tblPr.getElementsByTagName('w:tblTitle')[0];
          const tblDescEl = tblPr.getElementsByTagName('w:tblDescription')[0];
          caption = tblCaptionEl?.getAttribute('w:val') ||
                    tblTitleEl?.getAttribute('w:val') ||
                    tblDescEl?.getAttribute('w:val') ||
                    undefined;
        }

        metadata = {
          headers: headers.some(h => h.length > 0) ? headers : undefined,
          tableDimensions: { rows, cols },
          caption
        };
      // No words: nothing but a picture or a break, with or without tabs around it.
      } else if (node.tagName === 'w:p' && !hasWords(text)) {
        if (node.getElementsByTagName('w:drawing').length > 0) {
          const isChart = node.getElementsByTagName('c:chart').length > 0 || rawXml.includes('drawingml/2006/chart');
          if (isChart) {
            // P2 loop-back: resolve the referenced chart part and sniff it —
            // 2D parts are 'chart', only true 3D parts stay 'chart3d'.
            let summaryIs3D = false;
            try {
              const cChartEl = node.getElementsByTagName('c:chart')[0] as Element | undefined;
              const cRId = cChartEl?.getAttribute?.('r:id') || '';
              const relTarget = (cRId && summary.relationships?.[cRId]?.target) || '';
              const base = String(relTarget.split('/').pop() || '').toLowerCase();
              const part = (summary.charts || []).find((c: { id: string; xml: string }) =>
                base !== '' && String(c?.id || '').split('/').pop()?.toLowerCase() === base);
              const partXml = part?.xml || '';
              summaryIs3D = partXml ? detectChartKindFromXml(partXml).is3D : /<c:\w*3DChart[\s>]|<c:view3D>/.test(rawXml);
            } catch { summaryIs3D = /<c:\w*3DChart[\s>]|<c:view3D>/.test(rawXml); }
            type = summaryIs3D ? 'chart3d' : 'chart';
            preview = summaryIs3D ? '[3D Chart Visualization]' : '[Chart]';
          } else {
            type = 'image';
            preview = '[Embedded Image]';
          }
        } else if (node.getElementsByTagName('w:br').length > 0) {
          const brs = node.getElementsByTagName('w:br');
          for (let b = 0; b < brs.length; b++) {
            if (brs[b].getAttribute('w:type') === 'page') {
              type = 'pageBreak';
              preview = '[Page Break]';
              break;
            }
          }
        }
      }

      summary.nodes.push({
        id,
        type,
        preview,
        text,
        rawXml,
        charCount: text.length,
        isHeading,
        headingLevel,
        hasTrackedChanges,
        metadata
      });
    });

    // The nodes of the summary are in the order of the document. The map of nodes holds them in the order that they were first seen, so a node
    // that was added later (composed text, a table of contents) would come after everything else.
    summary.nodes = inDocumentOrder(this.documentDom, summary.nodes);

    // IN-07 + G2-6: embed a renderer-compatible nodePages map (+ geometry
    // params via pageSetup) so visual_review can resolve node_ids without the
    // fixed-45 heuristic diverging from canvas pagination. Explicit page breaks
    // consume exactly like the canvas paginator; density fallback scales with
    // the sectPr geometry. Labeled as an estimate until a live renderer map
    // overrides it downstream.
    // PERF: getStructuralSummary is broadcast up to 3x per op, and the
    // embedded pass is O(N·words). Cache by revision/identity (dirty-flag):
    // recompute only when nodes change; repeat broadcasts are O(1) hits.
    try {
      const sectPrXml: string = summary.pageSetup?.rawXml ?? '';
      const ordered = summary.nodes;
      // Cheap identity fingerprint: ids + text lengths (no word-splitting, so
      // O(N) integers vs the O(N·words) embedded pass). Guards against a missed
      // revision bump ever serving a stale map.
      let fingerprint = '';
      try {
        const parts: string[] = new Array(ordered.length);
        for (let i = 0; i < ordered.length; i++) {
          const n: StructuralSummary['nodes'][number] = ordered[i];
          parts[i] = `${n?.id ?? ''}:${(n?.text ?? '').length}:${(n?.type ?? '')}`;
        }
        // Simple FNV-ish hash to keep the key small for large docs.
        let h = 2166136261;
        const joined = parts.join('|');
        for (let i = 0; i < joined.length; i++) {
          h ^= joined.charCodeAt(i);
          h = Math.imul(h, 16777619);
        }
        fingerprint = `${summary.nodes.length}:${(h >>> 0).toString(36)}`;
      } catch {
        fingerprint = `${summary.nodes.length}`;
      }
      const cached = this._nodePagesCache;
      if (
        cached &&
        cached.rev === this._nodePagesRevision &&
        cached.sectPr === sectPrXml &&
        cached.nodeCount === summary.nodes.length &&
        cached.fingerprint === fingerprint
      ) {
        this._nodePagesCacheHits += 1;
        summary.nodePages = cached.nodePages;
        summary.totalPages = cached.totalPages;
        summary.pageMapSource = 'estimate';
        summary.pageMapEstimate = true;
        // linesPerPage is derivable but not part of the summary contract; the
        // cached totalPages/nodePages are the broadcast-critical fields.
      } else {
        this._nodePagesComputes += 1;
        const embedded = buildEmbeddedNodePages(ordered, summary.pageSetup?.rawXml);
        summary.nodePages = embedded.nodePages;
        summary.totalPages = embedded.totalPages;
        summary.pageMapSource = 'estimate';
        summary.pageMapEstimate = true;
        this._nodePagesCache = {
          rev: this._nodePagesRevision,
          sectPr: sectPrXml,
          nodeCount: summary.nodes.length,
          fingerprint,
          nodePages: embedded.nodePages,
          totalPages: embedded.totalPages,
          linesPerPage: embedded.linesPerPage,
        };
      }
    } catch { /* best-effort — summary stays valid without a map */ }

    return summary;
  }

  public sanitizePath(filePath: string): string {
    const normalized = filePath.replace(/\\/g, '/');
    if (normalized.includes('..') || normalized.startsWith('/') || /^[a-zA-Z]:/.test(normalized)) {
      throw new Error(`Security Violation: Zip Slip / path traversal attempt detected in ${filePath}`);
    }
    return normalized;
  }

  public getZipAdapter(): DocxZipAdapter {
    return {
      hasFile: (path: string) => !!this.zip.getEntry(this.sanitizePath(path)),
      readText: (path: string) => {
        const cleanPath = this.sanitizePath(path);
        const entry = this.zip.getEntry(cleanPath);
        if (!entry) throw new Error(`File not found: ${cleanPath}`);
        return entry.getData().toString('utf8');
      },
      readTextOrNull: (path: string) => {
        const cleanPath = this.sanitizePath(path);
        const entry = this.zip.getEntry(cleanPath);
        return entry ? entry.getData().toString('utf8') : null;
      },
      writeText: (path: string, content: string) => {
        const cleanPath = this.sanitizePath(path);
        assertNoXxe(content, cleanPath);
        assertNoXxeAdjacent(content, cleanPath);
        if (this.zip.getEntry(cleanPath)) {
          this.zip.updateFile(cleanPath, Buffer.from(content, 'utf8'));
        } else {
          this.zip.addFile(cleanPath, Buffer.from(content, 'utf8'));
        }
      },
      readBuffer: (path: string) => {
        const entry = this.zip.getEntry(this.sanitizePath(path));
        return entry ? entry.getData() : null;
      },
      entryNames: () => this.zip.getEntries().filter((e) => !e.isDirectory).map((e) => e.entryName),
      removeFile: (path: string) => {
        const entry = this.zip.getEntry(this.sanitizePath(path));
        if (entry) this.zip.deleteFile(entry);
      },
      writeBuffer: (path: string, content: Buffer) => {
        const cleanPath = this.sanitizePath(path);
        // Same gate as writeText: decode at the utf8 storage boundary (see
        // the UTF-16 note in ooxml/xxe-guard) and fail closed on DTD markup.
        assertNoXxe(content.toString('utf8'), cleanPath);
        assertNoXxeAdjacent(content.toString('utf8'), cleanPath);
        if (this.zip.getEntry(cleanPath)) {
          this.zip.updateFile(cleanPath, content);
        } else {
          this.zip.addFile(cleanPath, content);
        }
      }
    };
  }

  public getTrackedNodeIds(nodeIds?: string[]): string[] {
    const idsToCheck = nodeIds ? new Set(nodeIds) : null;
    const tracked: string[] = [];
    this.nodeMap.forEach((node, id) => {
      // Identity recursion: cell-scoped ids keep legacy root-only behavior.
      if (this.cellScopedIds.has(id)) return;
      if (idsToCheck && !idsToCheck.has(id)) return;
      if (nodeHasTrackedChanges(node)) tracked.push(id);
    });
    return tracked;
  }

  // --- AST layer: stable id assignment ---

  /** Orders AST blocks by where their element sits in the body; blocks inside one body child keep their order. */
  private sortBlocksInDocumentOrder(nodes: AstNode[]): void {
    const body = this.documentDom.getElementsByTagName('w:body')[0];
    if (!body || nodes.length < 2) return;
    const topIndex = new Map<unknown, number>();
    let position = 0;
    for (let child = body.firstChild; child; child = child.nextSibling) {
      if (child.nodeType === 1) topIndex.set(child, position++);
    }
    const keyOf = (element: Element): number => {
      let current: Node | null = element as unknown as Node;
      while (current && current.parentNode !== (body as unknown as Node)) current = current.parentNode;
      return current ? topIndex.get(current) ?? Number.MAX_SAFE_INTEGER : Number.MAX_SAFE_INTEGER;
    };
    const keyed = nodes.map((node, index) => ({ node, index, key: keyOf(node.xml as Element) }));
    if (keyed.every((entry, i) => i === 0 || keyed[i - 1].key <= entry.key)) return;
    keyed.sort((a, b) => a.key - b.key || a.index - b.index);
    keyed.forEach((entry, i) => {
      nodes[i] = entry.node;
    });
  }

  /**
   * The document as typed data: `metadata`, `sections` with their `nodes` (paragraphs and tables, each with a stable `id`), `styles`, `numbering` and `relationships`.
   * Edits name a node by its id.
   *
   * @public
   */
  public async getAST(): Promise<DocumentAST> {
    return this.readAST();
  }


  /**
   * The header and footer lists, their texts and the first-page flags, from the parts as they are now. The reader fills them with it,
   * and the engine again after an edit, so that both say the same.
   *
   * @internal
   */
  public readHeaderFooterParts(ast: DocumentAST): void {
    ast.headers = ast.headers ?? {};
    ast.footers = ast.footers ?? {};
    for (const map of [ast.headers, ast.footers]) for (const key of Object.keys(map)) delete map[key];
    delete ast.metadata.headerText;
    delete ast.metadata.footerText;

    // Extract headers and footers
    const body = this.documentDom.getElementsByTagName('w:body')[0];
    const fileSections = listFileSections(body);
    // The first section's properties feed the parity flags below.
    const sectPr = fileSections[0].sectPr;

    // Every section's references count, first section first: a part only a
    // later section references still gets its real type (first/even/default),
    // and a part several sections share keeps the type of the first to use it.
    const headerRefs: Array<{ type: 'default' | 'first' | 'even'; rId: string; section: number }> = [];
    const footerRefs: Array<{ type: 'default' | 'first' | 'even'; rId: string; section: number }> = [];
    for (const [section, fileSection] of fileSections.entries()) {
      if (!fileSection.sectPr) continue;
      const hRefs = fileSection.sectPr.getElementsByTagName('w:headerReference');
      for (let i = 0; i < hRefs.length; i++) {
        const hEl = hRefs[i];
        const rId = hEl.getAttribute('r:id') || '';
        const hType = (hEl.getAttribute('w:type') || 'default') as 'default' | 'first' | 'even';
        if (rId) headerRefs.push({ type: hType, rId, section });
      }
      const fRefs = fileSection.sectPr.getElementsByTagName('w:footerReference');
      for (let i = 0; i < fRefs.length; i++) {
        const fEl = fRefs[i];
        const rId = fEl.getAttribute('r:id') || '';
        const fType = (fEl.getAttribute('w:type') || 'default') as 'default' | 'first' | 'even';
        if (rId) footerRefs.push({ type: fType, rId, section });
      }
    }

    for (const entry of this.zip.getEntries()) {
      const headerMatch = entry.entryName.match(/^word\/(header\d+\.xml)$/i);
      const footerMatch = entry.entryName.match(/^word\/(footer\d+\.xml)$/i);
      if (headerMatch) {
        try {
          const xmlStr = entry.getData().toString('utf8');
          assertNoXxe(xmlStr, entry.entryName);
          assertNoXxeAdjacent(xmlStr, entry.entryName);
          const doc = this.parser.parseFromString(xmlStr, 'text/xml');
          const text = visibleText(doc.documentElement).trim();
          const fileName = headerMatch[1];
          const matchedRelId = Object.keys(ast.relationships).find(id => {
            const target = ast.relationships[id].target;
            return target === fileName || target === `word/${fileName}` || target.endsWith(fileName);
          });
          const ref = headerRefs.find(r => r.rId === matchedRelId);
          const headerType = ref?.type || 'default';
          const headerObj = { type: headerType, xml: doc.documentElement, text };
          if (matchedRelId) {
            ast.headers[matchedRelId] = headerObj;
          }
          ast.headers[fileName] = headerObj;
        } catch { /* ignore — best-effort header parse */ }
      } else if (footerMatch) {
        try {
          const xmlStr = entry.getData().toString('utf8');
          assertNoXxe(xmlStr, entry.entryName);
          assertNoXxeAdjacent(xmlStr, entry.entryName);
          const doc = this.parser.parseFromString(xmlStr, 'text/xml');
          const text = visibleText(doc.documentElement).trim();
          const fileName = footerMatch[1];
          const matchedRelId = Object.keys(ast.relationships).find(id => {
            const target = ast.relationships[id].target;
            return target === fileName || target === `word/${fileName}` || target.endsWith(fileName);
          });
          const ref = footerRefs.find(r => r.rId === matchedRelId);
          const footerType = ref?.type || 'default';
          const footerObj = { type: footerType, xml: doc.documentElement, text };
          if (matchedRelId) {
            ast.footers[matchedRelId] = footerObj;
          }
          ast.footers[fileName] = footerObj;
        } catch { /* ignore — best-effort footer parse */ }
      }
    }

    // The text of the first section that has one, its default page before its first or even page. A part no section shows comes last.
    const firstText = (refs: typeof headerRefs, parts: NonNullable<typeof ast.headers>): string | undefined => {
      const shown = [...refs].sort((a, b) => a.section - b.section || Number(a.type !== 'default') - Number(b.type !== 'default')).map((ref) => parts[ref.rId]?.text);
      return shown.find(Boolean) ?? Object.keys(parts).sort().map((key) => parts[key]?.text).find(Boolean);
    };
    const headerText = firstText(headerRefs, ast.headers);
    const footerText = firstText(footerRefs, ast.footers);
    if (headerText) ast.metadata.headerText = headerText;
    if (footerText) ast.metadata.footerText = footerText;

    // ST-09 G1b: expose sectPr parity flags on the AST for renderer parity gating.
    try {
      const sectPrXmlForFlags = sectPr ? this.serializer.serializeToString(sectPr) : '';
      ast.sectPrFlags = {
        titlePg: /<w:titlePg(?:\s[^>]*)?(?:\/>|>)/i.test(sectPrXmlForFlags),
        evenAndOddHeaders: settingsFlag(this.getZipAdapter().readTextOrNull(SETTINGS_PART), 'w:evenAndOddHeaders')
      };
    } catch { ast.sectPrFlags = { titlePg: false, evenAndOddHeaders: false }; }
  }

  /**
   * Gives these blocks the type and facts that a reader of the saved file finds in their XML. Relationships are written to the package
   * first, so that a chart made just now is found.
   */
  public readAgain(blocks: AstNode[], ast: DocumentAST): void {
    if (blocks.length === 0) return;
    // Only a chart is read through a relationship.
    if (blocks.some((node) => (node.xml as Element).getElementsByTagName('c:chart').length > 0)) this.syncRelationshipsToZip(ast);
    for (const node of blocks) {
      const read = this.readBlock(node.id, node.xml as Element);
      node.type = read.type;
      node.metadata = read.metadata;
    }
  }

  /** Reads one block of the body as a reader of the file does: its type, its facts and, for a chart, what the chart part holds. */
  private readBlock(id: string, element: Element): AstNode {
    const xmlStr = this.serializer.serializeToString(element);

    let nodeType: 'paragraph' | 'table' | 'chart' | 'chart3d' | 'image' | 'equation' | 'field' | 'list' = element.tagName === 'w:p' ? 'paragraph' : 'table';
    let chartData: { title?: string; categories?: string[]; series?: { name: string; values: number[]; xValues?: number[]; unpairedX?: number; unpairedY?: number }[]; chartType?: string; holeSize?: number; style?: ChartStyle; synthetic?: boolean } | undefined = undefined;
    // P2 loop-back: provisional 2D default; refined by sniffing the loaded
    // chart part below (only true 3D parts become 'chart3d').
    let detectedChart: { is3D: boolean; chartType: string } | undefined = undefined;

    if (element.tagName === 'w:p' && (xmlStr.includes('http://schemas.openxmlformats.org/drawingml/2006/chart') || xmlStr.includes('c:chart'))) {
      nodeType = 'chart';
      const chartEl = element.getElementsByTagName('c:chart')[0];
      const rId = chartEl?.getAttribute('r:id');
      if (rId && this.zip) {
        const relsEntry = this.zip.getEntry('word/_rels/document.xml.rels');
        if (relsEntry) {
          try {
            const relsRaw = relsEntry.getData().toString('utf8');
            assertNoXxe(relsRaw, 'word/_rels/document.xml.rels');
            assertNoXxeAdjacent(relsRaw, 'word/_rels/document.xml.rels');
            const relsDoc = this.parser.parseFromString(relsRaw, 'text/xml');
            const relNodes = relationshipElements(relsDoc);
            for (let i = 0; i < relNodes.length; i++) {
              if (relNodes[i].getAttribute('Id') === rId) {
                const target = relNodes[i].getAttribute('Target') || '';
                const chartPath = target.startsWith('word/') ? target : `word/${target}`;
                const chartEntry = this.zip.getEntry(chartPath);
                if (chartEntry) {
                  const chartXml = chartEntry.getData().toString('utf8');
                  assertNoXxe(chartXml, chartPath);
                  assertNoXxeAdjacent(chartXml, chartPath);
                  // P2 loop-back: element sniffing of the loaded chart part —
                  // never a hardcoded 3D label.
                  detectedChart = detectChartKindFromXml(chartXml);
                  nodeType = detectedChart.is3D ? 'chart3d' : 'chart';
                  const chartDoc = this.parser.parseFromString(chartXml, 'text/xml');
                  const chartRoot = chartDoc?.documentElement as Element | undefined;
                  const titleEl = chartRoot ? chartTitleElement(chartRoot) : undefined;
                  const titleText = titleEl ? (titleEl.getElementsByTagName('a:t')[0]?.textContent ?? undefined) : undefined;
                  // Provenance: never fabricate a title. A missing title
                  // stays undefined; it does not make the part synthetic.
                  const title: string | undefined = titleText || undefined;
                  const holeEl = chartRoot ? chartElementDescendants(chartRoot, 'holeSize')[0] : undefined;
                  const holeSize = holeEl ? parseInt(holeEl.getAttribute('val') || '', 10) : undefined;
                  const pickCache = (parent: Element, names: string[]): Element | undefined => {
                    for (const name of names) {
                      const found = chartElementDescendants(parent, name)[0];
                      if (found) return found;
                    }
                    return undefined;
                  };
                  const pointValues = (container: Element): string[] => chartElementDescendants(container, 'pt')
                    .map((pt) => chartElementDescendants(pt, 'v')[0]?.textContent ?? '');
                  // Support both referenced caches and inline literals:
                  // strCache (inside strRef) first, strLit as fallback.
                  // xVal/yVal fallbacks are scatter-only: bubble parts also
                  // use them but are not a supported shared-x family.
                  const isScatterPart = detectedChart?.chartType === 'scatter';
                  const scatterXText = isScatterPart && chartRoot
                    ? chartScatterXValuesBySeries(chartRoot)
                    : [];
                  const catEl = chartRoot ? chartElementDescendants(chartRoot, 'cat')[0] : undefined;
                  const catContainer = catEl
                    ? pickCache(catEl, ['strCache', 'strLit'])
                    : undefined;
                  let categories: string[] = isScatterPart
                    ? (scatterSeriesXList(scatterXText, 0) ?? (catContainer ? pointValues(catContainer) : []))
                    : catContainer ? pointValues(catContainer) : [];
                  const series: { name: string; color?: string; values: number[]; xValues?: number[]; unpairedX?: number; unpairedY?: number; chartType?: 'column' | 'line'; axis?: 'primary' | 'secondary' }[] = [];
                  const serEls = chartRoot ? chartElementDescendants(chartRoot, 'ser') : [];
                  const comboPart = detectedChart?.chartType === 'combo';
                  if (comboPart) {
                    serEls.sort((a, b) => {
                      const ai = Number(chartElementDescendants(a, 'idx')[0]?.getAttribute('val') ?? Number.NaN);
                      const bi = Number(chartElementDescendants(b, 'idx')[0]?.getAttribute('val') ?? Number.NaN);
                      return ai - bi;
                    });
                  }
                  for (let sIdx = 0; sIdx < serEls.length; sIdx++) {
                    const ser = serEls[sIdx];
                    const txEl = chartElementDescendants(ser, 'tx')[0];
                    const nameMatch = txEl ? chartElementDescendants(txEl, 'v')[0]?.textContent : undefined;
                    const sName = nameMatch || 'Series';
                      const seriesColor = seriesFillColor(ser);
                    // numCache (inside numRef) first, numLit as fallback.
                    const valEl = chartElementDescendants(ser, 'val')[0];
                    const yValEl = isScatterPart && !valEl ? chartElementDescendants(ser, 'yVal')[0] : undefined;
                    const valContainer = valEl
                      ? pickCache(valEl, ['numCache', 'numLit'])
                      : yValEl
                        ? pickCache(yValEl, ['numCache', 'numLit'])
                        : undefined;
                    // Scatter reads x and y by c:pt idx, then pairs only
                    // points where both sides exist, so a sparse list can
                    // never shift one coordinate onto another point.
                    const xOverride = isScatterPart ? scatterSeriesXList(scatterXText, sIdx) : undefined;
                    if (isScatterPart && xOverride !== undefined && valContainer) {
                      const paired = pairScatterPointTexts(xOverride, chartPointTextsByIndex(valContainer));
                      series.push({
                        name: sName,
                        ...(seriesColor ? { color: seriesColor } : {}),
                        values: paired.values,
                        ...(paired.xValues.length > 0 ? { xValues: paired.xValues } : {}),
                        ...(paired.unpairedX > 0 ? { unpairedX: paired.unpairedX } : {}),
                        ...(paired.unpairedY > 0 ? { unpairedY: paired.unpairedY } : {}),
                      });
                      continue;
                    }
                    if (isScatterPart && xOverride !== undefined) {
                      // No y container: the whole x list is unpaired, but it
                      // still belongs to the series and must be reported.
                      const xOnly = scatterXOnlyValues(xOverride);
                      series.push({
                        name: sName,
                        ...(seriesColor ? { color: seriesColor } : {}),
                        values: [],
                        ...(xOnly.xValues.length > 0 ? { xValues: xOnly.xValues } : {}),
                        ...(xOnly.unpairedX > 0 ? { unpairedX: xOnly.unpairedX } : {}),
                      });
                      continue;
                    }
                    const values = valContainer
                      ? pointValues(valContainer).map((v) => parseFloat(v) || 0)
                      : [];
                    let comboType: 'column' | 'line' | undefined;
                    let comboAxis: 'primary' | 'secondary' | undefined;
                    if (comboPart) {
                      let plot: Element | null = ser.parentNode as Element | null;
                      while (plot && plot.localName !== 'barChart' && plot.localName !== 'lineChart') plot = plot.parentNode as Element | null;
                      if (plot) {
                        comboType = plot.localName === 'lineChart' ? 'line' : 'column';
                        const axIds = chartElementDescendants(plot, 'axId').map((el) => el.getAttribute('val'));
                        comboAxis = axIds.includes('2001') || axIds.includes('2002') ? 'secondary' : 'primary';
                      }
                    }
                    series.push({
                      name: sName,
                      ...(seriesColor ? { color: seriesColor } : {}),
                      values,
                      ...(comboType ? { chartType: comboType } : {}),
                      ...(comboAxis ? { axis: comboAxis } : {}),
                    });
                  }
                  // Scatter categories mirror the first series' paired x
                  // list, so holes a sparse c:xVal list dropped cannot leave
                  // categories.length out of step with xValues.length.
                  if (isScatterPart && series.length > 0 && series[0].xValues !== undefined) {
                    categories = series[0].xValues.map((value) => String(value));
                  }
                  // Provenance: never fabricate. A chart is synthetic only
                  // when data could not be hydrated: no shared categories
                  // and no per-series x list, no series, or no plot type.
                  // A missing title alone does not hide real data.
                  const hasPlot = findPlotElementLocalNames(chartXml).length > 0 || hasPlotLocalName(chartXml, 'view3D');
                  const resolvedChartType: string | undefined = hasPlot ? detectedChart?.chartType : undefined;
                  const hasAnyX = categories.length > 0 || series.some((s) => s.xValues !== undefined && s.xValues.length > 0);
                  const synthetic = !hasAnyX || series.length === 0 || !resolvedChartType;
                  let chartStyle: ChartStyle | undefined;
                  try { chartStyle = readChartStyle(chartXml); } catch { chartStyle = undefined; }
                  let chartFloating: ChartStyle['floating'];
                  try { chartFloating = readChartFloating(element); } catch { chartFloating = undefined; }
                  if (chartFloating !== undefined) chartStyle = { ...(chartStyle ?? {}), floating: chartFloating };
                  chartData = {
                    ...(title !== undefined ? { title } : {}),
                    categories,
                    series,
                    chartType: resolvedChartType,
                    ...(holeSize !== undefined ? { holeSize } : {}),
                    ...(chartStyle !== undefined ? { style: chartStyle } : {}),
                    ...(synthetic ? { synthetic: true } : {}),
                  };
                }
                break;
              }
            }
          } catch (e) {
            if (e instanceof Error && (/XXE|DTD|E_VALIDATION/.test(e.message))) throw e;
          }
        }
      }
    }

    if (nodeType === 'paragraph') nodeType = blockType(element, xmlStr);

    // Persisted-callout rebuild: save strips data-astra-id, so a reopened
    // callout table carries no marker — its structure is re-read here into
    // the same metadata.callout shape live inserts carry.
    const persistedCallout = element.tagName === 'w:tbl' && nodeType === 'table'
      ? detectPersistedCallout(element)
      : undefined;

    const node: AstNode = {
      id,
      type: nodeType,
      xml: element,
      metadata: {
        ...blockFacts(element, xmlStr),
        ...(persistedCallout
          ? { callout: { theme: persistedCallout.theme, title: persistedCallout.title } }
          : {}),
        chartData,
        categories: chartData?.categories,
        series: chartData?.series,
        // Provenance: no 'column' default. Unknown stays undefined so TOON
        // renders explicit-unknown ([CH:?]) instead of a fabricated type.
        chartType: chartData?.chartType ?? detectedChart?.chartType,
      },
      version: 1,
      checksum: ''
    };
    return checksumOnRead(node);
  }

  /**
   * `getAST` without the promise: reading the document waits for nothing.
   *
   * @internal
   */
  public readAST(): DocumentAST {
    const ast: DocumentAST = {
      metadata: {},
      sections: [],
      styles: {},
      numbering: { abstractNum: {}, concreteNum: {} },
      relationships: {},
      headers: {},
      footers: {},
      mediaFiles: {},
      settings: {
        trackChanges: false,
        defaultAuthor: resolveDefaultAuthor()
      },
      nextChangeId: 1
    };

    // Blank and parsed documents default to tracking OFF. A real
    // <w:trackRevisions/> flag in word/settings.xml opts back in
    // (an explicit w:val="false" keeps it OFF).
    try {
      const settingsXml = this.getZipAdapter().readTextOrNull('word/settings.xml');
      if (settingsXml) {
        assertNoXxe(settingsXml, 'word/settings.xml');
        assertNoXxeAdjacent(settingsXml, 'word/settings.xml');
        const flag = /<w:trackRevisions(?=[\s/>])[^>]*>/.exec(settingsXml);
        if (flag && !/w:val\s*=\s*["'](false|0|off|no)["']/i.test(flag[0])) {
          ast.settings.trackChanges = true;
        }
      }
    } catch (err: unknown) {
      if (err instanceof Error && (/XXE|DTD|E_VALIDATION/.test(err.message))) throw err;
      /* unreadable settings part: tracking stays OFF */
    }

    // Populate the relationships map from word/_rels/document.xml.rels so that
    // rId allocation (RelationshipsManipulator.calculateMaxRId) sees real rels
    // and never collides with existing entries such as rId1 = styles.xml.
    const docRelsXml = this.getZipAdapter().readTextOrNull('word/_rels/document.xml.rels');
    if (docRelsXml) {
      assertNoXxe(docRelsXml, 'word/_rels/document.xml.rels');
      assertNoXxeAdjacent(docRelsXml, 'word/_rels/document.xml.rels');
      const relsDoc = this.parser.parseFromString(docRelsXml, 'text/xml');
      const rels = relationshipElements(relsDoc);
      for (let i = 0; i < rels.length; i++) {
        const rel = rels[i];
        const rId = rel.getAttribute('Id');
        if (!rId) continue;
        const targetModeAttr = rel.getAttribute('TargetMode');
        ast.relationships[rId] = {
          type: rel.getAttribute('Type') || '',
          target: rel.getAttribute('Target') || '',
          ...(targetModeAttr ? { targetMode: targetModeAttr as 'External' | 'Internal' } : {})
        };
      }
    }

    // Body-level blocks in document order; grouped into the file's sections
    // once the section properties have been read (see parser/sections.ts).
    const rootNodes: AstNode[] = [];

    // BX-03: hydrate ast.numbering from the stored part so list definitions
    // survive across sessions and rezip can write them back.
    try {
      const numberingXml = this.getZipAdapter().readTextOrNull('word/numbering.xml');
      if (numberingXml) {
        new NumberingManipulator(ast).parseNumbering(numberingXml);
      }
    } catch (err: unknown) {
      if (err instanceof Error && (/XXE|DTD|E_VALIDATION/.test(err.message))) throw err;
      /* numbering stays empty — document simply has no lists */
    }

    // E2 (F-1): hydrate ast.metadata from docProps/core.xml. A missing file
    // or missing fields leaves the corresponding fields undefined — never
    // throws here (many docs lack core.xml entirely). XXE/DTD payloads and
    // malformed core XML (E_VALIDATION) stay loud (fail-closed, matches the
    // document.xml/styles.xml posture).
    try {
      const coreXml = this.getZipAdapter().readTextOrNull('docProps/core.xml');
      if (coreXml) {
        Object.assign(ast.metadata, parseCorePropertiesXml(coreXml));
      }
    } catch (err: unknown) {
      if (err instanceof Error && (/XXE|DTD|E_VALIDATION/.test(err.message))) throw err;
      /* core props stay empty — document simply has none */
    }

    for (const [id, element] of this.nodeMap.entries()) {
      // Identity recursion: cell-scoped paragraphs are addressable via
      // getNode/readNode but are NOT root AST nodes (the table owns them).
      if (this.cellScopedIds.has(id)) continue;
      rootNodes.push(this.readBlock(id, element));
    }
    
    // Extract media files into AST
    for (const entry of this.zip.getEntries()) {
      if (entry.entryName.startsWith('word/media/') && !entry.isDirectory) {
        const buf = entry.getData();
        ast.mediaFiles[entry.entryName] = buf;
        ast.mediaFiles[path.basename(entry.entryName)] = buf;
        ast.mediaFiles[entry.entryName.replace(/^word\//, '')] = buf;
      }
    }

    this.readHeaderFooterParts(ast);
    const fileSections = listFileSections(this.documentDom.getElementsByTagName('w:body')[0]);

    // Reserve revision IDs across WordprocessingML parts, including headers and notes.
    ast.nextChangeId = firstFreeRevisionId(this.maxPackageRevisionId());

    // The node map lists a block where it was registered, so a block an operation put in the middle of the
    // document (its id is added after the others) would come last. Put the blocks in the order of the body.
    this.sortBlocksInDocumentOrder(rootNodes);

    // One section per section the file defines; a file with no break has just sec_root.
    ast.sections.push(...splitIntoSections(rootNodes, fileSections));
    // The gutter edge is a setting of the document, not of a section; every section carries it so that width arithmetic can use it.
    try {
      const settingsXml = this.getZipAdapter().readTextOrNull('word/settings.xml');
      const atTop = settingsXml !== null && /<w:gutterAtTop(\s[^>]*)?\/?>/.test(settingsXml) && !/<w:gutterAtTop[^>]*w:val="(0|false|off)"/.test(settingsXml);
      if (atTop) for (const s of ast.sections) if (s.pageSetup) s.pageSetup.gutterAtTop = true;
    } catch { /* a document without settings has the gutter on the left */ }
    // BX-03: cache the live AST reference for bare-rezip numbering sync (see
    // field docs). Mutations via NumberingManipulator land in this object.
    //
    // D1R2-2 (second-getAST loss): a previous getAST() reference may hold
    // UNSAVED numbering defs (list.create minted in memory, zip not yet
    // rewritten). Blindly overwriting the cache dropped them: the fresh AST
    // hydrates numbering from the zip (which lacks them), and a later bare
    // rezip() persisted the empty maps. Fix: carry over any abstract/concrete
    // entries the fresh hydration missed. Deletions are NOT resurrected
    // across an explicit prune+rezip (prune deletes the zip part, so a later
    // hydration has nothing to re-add); reload/restore clear the cache so
    // rewound zips still win. Relationships are deliberately NOT merged (rels
    // hydrate fully from the zip; the numbering rel is re-added by
    // syncNumberingToZip on the next save).
    const prevNumberingAst = this.lastAstForNumbering;
    if (prevNumberingAst && prevNumberingAst !== (ast as DocumentAST)) {
      try {
        if (!ast.numbering) ast.numbering = { abstractNum: {}, concreteNum: {} };
        if (!ast.numbering.abstractNum) ast.numbering.abstractNum = {};
        if (!ast.numbering.concreteNum) ast.numbering.concreteNum = {};
        const prevAbs = (prevNumberingAst.numbering?.abstractNum ?? {}) as Record<string, Element>;
        const prevConc = (prevNumberingAst.numbering?.concreteNum ?? {}) as Record<string, Element>;
        for (const [id, el] of Object.entries(prevAbs)) {
          if (!Object.prototype.hasOwnProperty.call(ast.numbering.abstractNum, id)) {
            (ast.numbering.abstractNum as Record<string, Element>)[id] = el as Element;
          }
        }
        for (const [id, el] of Object.entries(prevConc)) {
          if (!Object.prototype.hasOwnProperty.call(ast.numbering.concreteNum, id)) {
            (ast.numbering.concreteNum as Record<string, Element>)[id] = el as Element;
          }
        }
      } catch { /* carry-over stays best-effort — fresh hydration is authoritative */ }
    }
    this.lastAstForNumbering = ast;
    return ast;
  }

  public serializeAST(): Buffer {
    // Because the AST Node's .xml property points to the live DOM elements in this.documentDom,
    // any updates to AST nodes are already reflected in the DOM. 
    // We just need to remove 'data-astra-id' attributes and rezip.
    return this.rezip();
  }

  // --- Query Interface (Task 1.5) ---

  public getNodeFromAST(ast: DocumentAST, id: string): AstNode | undefined {
    return getNodeFromAST(ast, id);
  }

  public searchNodesInAST(ast: DocumentAST, query: string): AstNode[] {
    const results: AstNode[] = [];
    const lowerQuery = query.toLowerCase();
    // Extended projection: legacy body w:t text plus chart title/categories/
    // series, equation m:t runs, footnote/endnote bodies behind their
    // reference ids, and w:delText revision text. Every extension resolves
    // to the host body node, so hit ids stay stable and usable as batch
    // targets. Bad query input throws here exactly as before.
    const decodeEntities = (s: string): string =>
      s
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'")
        .replace(/&amp;/g, '&');
    const noteBodyById = (partPath: string, tag: string): Map<string, string> => {
      const out = new Map<string, string>();
      try {
        const raw = this.getZipAdapter().readTextOrNull(partPath);
        if (!raw) return out;
        assertNoXxe(raw, partPath);
        assertNoXxeAdjacent(raw, partPath);
        const blockRe = new RegExp(`<${tag}\\b[^>]*w:id="([^"]+)"[^>]*>([\\s\\S]*?)<\\/${tag}>`, 'g');
        let block: RegExpExecArray | null;
        while ((block = blockRe.exec(raw)) !== null) {
          const body = block[2];
          const pieces: string[] = [];
          const textRe = /<(?:w:t|w:delText|m:t)\b[^>]*>([^<]*)<\/(?:w:t|w:delText|m:t)>/g;
          let piece: RegExpExecArray | null;
          while ((piece = textRe.exec(body)) !== null) {
            if (piece[1]) pieces.push(decodeEntities(piece[1]));
          }
          if (pieces.length > 0) out.set(block[1], pieces.join(' '));
        }
      } catch (err: unknown) {
        if (err instanceof Error && (/XXE|DTD|E_VALIDATION/.test(err.message))) throw err;
        // Missing or unparsable note part: no note bodies indexed.
      }
      return out;
    };
    const footnoteBodies = noteBodyById('word/footnotes.xml', 'w:footnote');
    const endnoteBodies = noteBodyById('word/endnotes.xml', 'w:endnote');
    for (const sec of ast.sections) {
      for (const node of sec.nodes) {
        const baseText = (node.metadata.text as string).toLowerCase();
        if (baseText.includes(lowerQuery)) {
          results.push(node);
          continue;
        }
        const extra: string[] = [];
        try {
          const md = node.metadata as unknown as Record<string, unknown>;
          const chartData = md['chartData'] as Record<string, unknown> | undefined;
          const pushStr = (v: unknown): void => {
            if (typeof v === 'string' && v.length > 0) extra.push(v);
          };
          const pushStrOrNum = (v: unknown): void => {
            if (typeof v === 'string' && v.length > 0) extra.push(v);
            else if (typeof v === 'number' && Number.isFinite(v)) extra.push(String(v));
          };
          pushStr(chartData?.['title']);
          const rawCategories = (chartData && Array.isArray(chartData['categories']) &&
            (chartData['categories'] as unknown[]).length > 0
            ? chartData['categories']
            : md['categories']) as unknown;
          if (Array.isArray(rawCategories)) {
            for (const c of rawCategories) pushStrOrNum(c);
          }
          const rawSeries = (chartData && Array.isArray(chartData['series']) &&
            (chartData['series'] as unknown[]).length > 0
            ? chartData['series']
            : md['series']) as unknown;
          if (Array.isArray(rawSeries)) {
            for (const s of rawSeries) {
              if (typeof s === 'string') { pushStr(s); continue; }
              if (s && typeof s === 'object') {
                const rec = s as Record<string, unknown>;
                pushStr(rec['name']);
                if (Array.isArray(rec['values'])) {
                  for (const v of rec['values'] as unknown[]) pushStrOrNum(v);
                }
              }
            }
          }
          const el = node.xml as unknown as Element | undefined;
          if (el && typeof (el as Element).getElementsByTagName === 'function') {
            const domEl = el as Element;
            const mathRuns = domEl.getElementsByTagName('m:t');
            for (let i = 0; i < mathRuns.length; i++) {
              const t = (mathRuns[i] as unknown as Element).textContent;
              if (typeof t === 'string' && t.length > 0) extra.push(t);
            }
            const delRuns = domEl.getElementsByTagName('w:delText');
            for (let i = 0; i < delRuns.length; i++) {
              const t = (delRuns[i] as unknown as Element).textContent;
              if (typeof t === 'string' && t.length > 0) extra.push(t);
            }
            const fnRefs = domEl.getElementsByTagName('w:footnoteReference');
            for (let i = 0; i < fnRefs.length; i++) {
              const refId = (fnRefs[i] as unknown as Element).getAttribute?.('w:id');
              if (typeof refId === 'string' && footnoteBodies.has(refId)) {
                extra.push(footnoteBodies.get(refId) as string);
              }
            }
            const enRefs = domEl.getElementsByTagName('w:endnoteReference');
            for (let i = 0; i < enRefs.length; i++) {
              const refId = (enRefs[i] as unknown as Element).getAttribute?.('w:id');
              if (typeof refId === 'string' && endnoteBodies.has(refId)) {
                extra.push(endnoteBodies.get(refId) as string);
              }
            }
          }
        } catch {
          // Per-node extras stay best-effort; the legacy base match stands.
        }
        if (extra.length > 0 && extra.join('\n').toLowerCase().includes(lowerQuery)) {
          results.push(node);
        }
      }
    }
    return results;
  }

  public async updateNodeInAST(ast: DocumentAST, nodeId: string, newXml: string) {
    this.writeNodeInAST(ast, nodeId, newXml);
  }

  /** `updateNodeInAST` without the promise. @internal */
  public writeNodeInAST(ast: DocumentAST, nodeId: string, newXml: string): void {
    // Fallback to legacy updateNode to safely parse and inject XML
    this.updateNode(nodeId, newXml);
    
    // Update AST specific fields (Version & Checksum tracking - Task 1.3)
    let node = this.getNodeFromAST(ast, nodeId);
    const updatedElement = this.nodeMap.get(nodeId);

    if (!node && updatedElement) {
      // If node was inserted into DOM/nodeMap after AST snapshot, register into AST
      const text = visibleText(updatedElement);
      node = {
        id: nodeId,
        type: 'paragraph',
        xml: updatedElement,
        metadata: {
          text,
          hasCitation: false,
          hasComment: false,
          hasBookmark: false,
          hasTrackedChanges: false,
          hasEquation: false,
          hasField: false,
          hasImage: false,
          hasHyperlink: false
        },
        version: 2,
        checksum: calculateNodeChecksumSync(newXml)
      };
      addNodeInDocumentOrder(ast.sections, node);
    } else if (node && updatedElement) {
      node.xml = updatedElement;
      node.version += 1;
      node.checksum = calculateNodeChecksumSync(newXml);
      
      // Re-extract text
      node.metadata.text = visibleText(updatedElement);
    }
  }

  // --- End AST layer ---

  public readNode(nodeId: string): string {
    // Security: Validate nodeId format to prevent traversal-like attempts, even though it's in-memory
    if (!/^[a-zA-Z0-9_:]+$/.test(nodeId)) {
      throw new Error(`Invalid Node ID format: ${nodeId}`);
    }

    const node = this.nodeMap.get(nodeId);
    if (!node) throw new Error(`Node ${nodeId} not found`);
    return this.serializer.serializeToString(node);
  }

  public updateNode(nodeId: string, newXml: string) {
    if (!/^[a-zA-Z0-9_:]+$/.test(nodeId)) {
      throw new Error(`Invalid Node ID format: ${nodeId}`);
    }

    const oldNode = this.nodeMap.get(nodeId);
    if (!oldNode) throw new Error(`Node ${nodeId} not found`);

    assertNoXxe(newXml, `node ${nodeId}`);

    // Parse the incoming XML string to ensure it is valid XML.
    // If it contains unbalanced tags or XML injection, DOMParser will throw or create a parsererror.
    const newDoc = this.parser.parseFromString(newXml, "text/xml");
    const parserError = newDoc.getElementsByTagName('parsererror');
    if (parserError.length > 0) {
      throw new Error("XML Injection or Invalid XML detected in input.");
    }

    const newNode = newDoc.documentElement;
    if (newNode.tagName !== oldNode.tagName) {
      throw new Error(`Tag mismatch: expected ${oldNode.tagName}, got ${newNode.tagName}`);
    }

    // Retain the assigned ID
    newNode.setAttribute('data-astra-id', nodeId);

    // A-4: preserve paragraph identity across wholesale rewrites. If the
    // replacement w:p carries no valid paraId of its own, it inherits the
    // old node's (resume-by-id keeps working after edits, and rollback
    // snapshots round-trip byte-identically).
    if (newNode.tagName === 'w:p' && !isValidParaId(newNode.getAttribute('w14:paraId'))) {
      const inherited = oldNode.getAttribute('w14:paraId');
      if (isValidParaId(inherited)) {
        newNode.setAttributeNS(W14_NS, 'w14:paraId', inherited!);
      }
    }

    // Replace in DOM
    oldNode.parentNode?.replaceChild(newNode, oldNode);

    // Update map
    this.nodeMap.set(nodeId, newNode);
    this._bumpNodePagesRevision();
  }

  public insertRootNode(rawXml: string, anchorId?: string, position: 'before' | 'after' | 'append' = 'append', customId?: string): string {
    assertNoXxe(rawXml, 'inserted node XML');

    const newDoc = this.parser.parseFromString(rawXml, "text/xml");
    const parserError = newDoc.getElementsByTagName('parsererror');
    if (parserError.length > 0) {
      throw new Error("XML Injection or Invalid XML detected in input.");
    }

    const newNode = newDoc.documentElement;
    const body = this.documentDom.getElementsByTagName('w:body')[0];
    if (!body) throw new Error("Invalid DOCX: missing w:body element");

    const newId = customId || `node_${parserNowMs()}_${Math.floor(parserRandomUnit() * 1000)}`;
    newNode.setAttribute('data-astra-id', newId);

    // A-4: inserted w:p roots get a minted w14:paraId now so the paragraph
    // carries a stable reload-surviving identity (session identity stays newId).
    if (newNode.tagName === 'w:p' && !isValidParaId(newNode.getAttribute('w14:paraId'))) {
      const seed = customId || `${anchorId || 'root'}:${position || 'after'}:${newNode.textContent || ''}`;
      newNode.setAttributeNS(W14_NS, 'w14:paraId', this.generateUniqueParaId(seed));
      const root = this.documentDom.documentElement;
      if (root && !root.hasAttribute('xmlns:w14')) {
        root.setAttributeNS(XMLNS_NS, 'xmlns:w14', W14_NS);
      }
    }

    if (anchorId && this.nodeMap.has(anchorId)) {
      const anchorNode = this.nodeMap.get(anchorId)!;
      // BX-11: resolve the TRUE parent (the anchor's own parent) instead of
      // assuming w:body. Anchors wrapped in w:sdt > w:sdtContent previously
      // had the new node ripped out to body level (mis-insert).
      let parent: Element = body;
      try {
        const trueParent = anchorNode.parentNode as Element | null;
        if (trueParent && trueParent.nodeType === 1) {
          parent = trueParent;
        }
      } catch { /* fall back to body */ }
      if (position === 'before') {
        parent.insertBefore(newNode, anchorNode);
      } else {
        parent.insertBefore(newNode, anchorNode.nextSibling);
      }
    } else {
      let sectPr: Element | undefined;
      for (let i = 0; i < body.childNodes.length; i++) {
        const child = body.childNodes[i] as Element;
        if (child.nodeType === 1 && child.tagName === 'w:sectPr') {
          sectPr = child;
          break;
        }
      }
      if (sectPr) {
        body.insertBefore(newNode, sectPr);
      } else {
        body.appendChild(newNode);
      }
    }

    this.nodeMap.set(newId, newNode);
    // BX-11: recursive nodeMap registration mirroring the read path
    // (assignStableIds/processContainer): inner w:p/w:tbl children of an
    // inserted w:sdt subtree become addressable instead of invisible to
    // TOON/ops/summaries (which iterate nodeMap).
    this.registerInsertedSubtree(newNode, newId);
    this._bumpNodePagesRevision();
    return newId;
  }

  /**
   * Makes a block that an operation put in the body by hand known by its id, so that a fresh read of the document lists it.
   *
   * @internal
   */
  public registerBlock(id: string, element: Element): void {
    this.nodeMap.set(id, element);
    this._bumpNodePagesRevision();
  }

  /**
   * BX-11: registers inner addressable children of an inserted subtree.
   * Mirrors the read-path recursion (w:sdt > w:sdtContent > w:p/w:tbl).
   * Plain w:p/w:tbl roots need nothing beyond the top-level registration.
   */
  private registerInsertedSubtree(root: Element, rootId: string): void {
    if (!root || root.tagName !== 'w:sdt') return;
    let childSeq = 0;
    const grantId = (prefix: string): string => {
      let candidate: string;
      do {
        childSeq++;
        candidate = `${rootId}__${prefix}${childSeq}`;
      } while (this.nodeMap.has(candidate));
      return candidate;
    };
    const walk = (container: Element): void => {
      for (let i = 0; i < container.childNodes.length; i++) {
        const node = container.childNodes[i] as Element;
        if (!node || node.nodeType !== 1) continue;
        if (node.tagName === 'w:p' || node.tagName === 'w:tbl') {
          const current = typeof node.hasAttribute === 'function' && node.hasAttribute('data-astra-id')
            ? node.getAttribute('data-astra-id')
            : null;
          if (!current || this.nodeMap.has(current)) {
            node.setAttribute('data-astra-id', grantId(node.tagName === 'w:p' ? 'p' : 't'));
          }
          this.nodeMap.set(node.getAttribute('data-astra-id')!, node);
        } else if (node.tagName === 'w:sdtContent' || node.tagName === 'w:sdt') {
          walk(node);
        }
      }
    };
    walk(root);
  }

  public replaceRootNode(nodeId: string, newXml: string): void {
    this.updateNode(nodeId, newXml);
  }

  public getNode(nodeId: string): Element | undefined {
    return this.nodeMap.get(nodeId);
  }

  /**
   * Identity recursion: stable ids minted for table-cell paragraphs
   * (w:tr/w:tc content). Resolvable via getNode/readNode/updateNode;
   * excluded from root-level summaries and AST node lists.
   */
  public getTableCellParagraphIds(): string[] {
    const out: string[] = [];
    for (const id of this.cellScopedIds) {
      if (this.nodeMap.get(id)?.tagName === 'w:p') out.push(id);
    }
    return out;
  }

  /** True when id belongs to table-cell content rather than a root node. */
  public isTableCellScopedId(id: string): boolean {
    return this.cellScopedIds.has(id);
  }

  /** All w:styleId values declared in word/styles.xml (for style-name resolution). */
  public getStyleIds(): string[] {
    if (!this.stylesDom) return [];
    return Array.from(this.stylesDom.getElementsByTagName('w:style'))
      .map(s => s.getAttribute('w:styleId'))
      .filter((v): v is string => !!v);
  }

  /**
   * Every `w:style` element of word/styles.xml by `w:styleId` (a new map each call; empty when the part is
   * missing). For reading only: the HTML and Markdown exports resolve formatting that comes from a style,
   * such as the italic of a Subtitle paragraph, from it.
   */
  public getStyleElements(): Map<string, Element> {
    const out = new Map<string, Element>();
    if (!this.stylesDom) return out;
    const docDefaults = this.stylesDom.getElementsByTagName('w:docDefaults')[0];
    if (docDefaults && !out.has('docDefaults')) out.set('docDefaults', docDefaults);
    for (const style of Array.from(this.stylesDom.getElementsByTagName('w:style'))) {
      const id = style.getAttribute('w:styleId');
      if (id && !out.has(id)) out.set(id, style);
    }
    return out;
  }

  public getDocDefaultsElement(): Element | undefined {
    return this.stylesDom?.getElementsByTagName('w:docDefaults')[0];
  }

  public deleteRootNode(nodeId: string): void {
    const node = this.nodeMap.get(nodeId);
    if (!node) throw new Error(`Node ${nodeId} not found`);
    node.parentNode?.removeChild(node);
    this.nodeMap.delete(nodeId);
    this._bumpNodePagesRevision();
  }

  /**
   * Drops a node id from the stable-id map after an external (AST-driven)
   * DOM removal, so stale lookups fail fast instead of returning detached XML.
   */
  public removeFromNodeMap(nodeId: string): void {
    this.nodeMap.delete(nodeId);
    this._bumpNodePagesRevision();
  }

  /**
   * Gives blocks new ids: `renames` maps a block's current id to the id it
   * should have. Used after the package was rewound and re-read, to give the
   * blocks back the ids callers were handed before. All renames apply
   * together, so ids may swap. Changes nothing and returns false when a
   * current id is unknown, two blocks would get the same id, or a new id
   * belongs to a block that is not being renamed.
   */
  public reassignNodeIds(renames: ReadonlyMap<string, string>): boolean {
    const wanted = new Set<string>();
    const elements = new Map<string, Element>();
    for (const [from, to] of renames) {
      const element = this.nodeMap.get(from);
      if (!element || wanted.has(to)) return false;
      if (this.nodeMap.has(to) && !renames.has(to)) return false;
      wanted.add(to);
      elements.set(from, element);
    }
    for (const from of elements.keys()) this.nodeMap.delete(from);
    for (const [from, element] of elements) {
      const to = renames.get(from) as string;
      element.setAttribute('data-astra-id', to);
      this.nodeMap.set(to, element);
    }
    if (elements.size > 0) this._bumpNodePagesRevision();
    return true;
  }

  /**
   * The <w:sectPr> of every section the file defines, in order: one per section
   * break paragraph, then the one at the end of the body. Properties kept inside
   * a tracked section change and sectPr elements in table cells are not sections
   * and are not listed.
   */
  public getSectPrElements(): Element[] {
    const body = this.documentDom.getElementsByTagName('w:body')[0];
    return listFileSections(body).flatMap((fileSection) => (fileSection.sectPr ? [fileSection.sectPr] : []));
  }

  /** The <w:sectPr> that ends the body (the last section's properties), if the file has one. */
  public getBodySectPr(): Element | null {
    return bodySectPr(this.documentDom.getElementsByTagName('w:body')[0]);
  }

  public readDocumentXml(): string {
    const live = this.serializeDocument();
    // While the DOM still says what the stored part says, a save keeps that part, so its bytes are the answer.
    // History records and compares this, so it must be what the file holds.
    if (live === this.storedDoms.document && this.isStoredPart('word/document.xml')) {
      return this.zip.getEntry('word/document.xml')!.getData().toString('utf8');
    }
    return live;
  }

  /** True when a header or footer of the package has a field that reads the end bookmark. */
  private countsToEndBookmark(name: string): boolean {
    const field = new RegExp(`PAGEREF ${name}(?![\\w])`);
    return this.zip.getEntries().some((e) => /^word\/(header|footer)\d*\.xml$/.test(e.entryName) && field.test(e.getData().toString('utf8')));
  }

  /**
   * Puts the end bookmarks that headers and footers count pages with where they belong. A body that ends with a table gets a closing
   * paragraph for one.
   *
   * @internal
   */
  public keepEndBookmarks(dom: Document): void {
    // A footer that counts pages to the end bookmark needs it in the last paragraph, after content was added or the paragraph was deleted.
    // Each run of page numbers ends with a bookmark of its own, for the headers and footers that count its pages.
    const sectPrs = Array.from(dom.getElementsByTagName('w:sectPr')).filter((el) => ['w:body', 'w:pPr'].includes((el.parentNode as Element).tagName) && (el.parentNode as Element).parentNode?.nodeName !== 'w:pPrChange');
    const runs = numberingRuns(sectPrs);
    const count = (runs[runs.length - 1] ?? 0) + 1;
    for (let run = 0; run < count - 1; run++) {
      const name = runBookmark(run, count);
      keepEndBookmark(dom, () => this.countsToEndBookmark(name), { name, section: runs.lastIndexOf(run) });
    }
    keepEndBookmark(dom, () => this.countsToEndBookmark(END_BOOKMARK));
  }

  /**
   * Ids for the rows and drawings of the headers, footers and notes that this save wrote, and for the paragraphs of the notes, the same
   * ids a caller is given for them. A part that no edit changed keeps its bytes.
   */
  private stampWordIdsInChangedParts(): void {
    const stories = this.zip.getEntries().filter((e) => /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(e.entryName));
    const changed = stories.filter((e) => e.entryName !== 'word/document.xml' && !this.isStoredPart(e.entryName));
    if (changed.length === 0) return;
    const used = new Set<string>();
    for (const entry of stories) {
      for (const m of entry.getData().toString('utf8').matchAll(/\s(?:w14:paraId|wp14:anchorId|wp14:editId)="([0-9A-Fa-f]{8})"/g)) used.add(m[1].toUpperCase());
    }
    const notes = new Map(this.getNoteParagraphIds().map((part) => [part.part, part.ids]));
    for (const entry of changed) {
      const xml = entry.getData().toString('utf8');
      const ids = notes.get(entry.entryName);
      const stamped = stampWordIdsInXml(ids ? stampPartParagraphIds(xml, ids) : xml, entry.entryName, used);
      if (stamped !== xml) this.zip.updateFile(entry.entryName, Buffer.from(stamped, 'utf8'));
    }
  }

  /** The DOM as a save writes it. */
  private serializeDocument(repairs?: string[]): string {
    // On the live document, so that an id stays the same from one save to the next.
    stampWordIds(this.documentDom);
    const cleanDom = this.documentDom.cloneNode(true) as Document;
    // Recursively strip temporary 'data-astra-id' attributes from all elements
    const stripAstraId = (el: Element) => {
      el.removeAttribute('data-astra-id');
      for (let i = 0; i < el.childNodes.length; i++) {
        const child = el.childNodes[i];
        if (child.nodeType === 1) stripAstraId(child as Element);
      }
    };
    if (cleanDom.documentElement) {
      stripAstraId(cleanDom.documentElement);
    }
    // Canonicalize DOM schema order (rPr, pPr, tblPr, tblBorders, tcPr, tblGrid, w14:paraId)
    canonicalizeDocumentDom(cleanDom, this.authoredMarkup, repairs);
    this.keepEndBookmarks(cleanDom);
    return declareIgnorableExtensions(this.serializer.serializeToString(cleanDom));
  }

  /** The ids of every paragraph of the body, and of the notes and comments, so no id given to a header or footer repeats one. */
  private paragraphIdsInUse(): { taken: Set<string>; reserved: Set<string> } {
    const taken = new Set<string>();
    const paras = this.documentDom.getElementsByTagName('w:p');
    for (let i = 0; i < paras.length; i++) {
      const v = (paras[i] as unknown as Element).getAttribute?.('w14:paraId');
      if (v && isValidParaId(v)) taken.add(v.toUpperCase());
    }
    const reserved = new Set<string>();
    const zip = this.getZipAdapter();
    for (const name of ['word/footnotes.xml', 'word/endnotes.xml', 'word/comments.xml', 'word/commentsExtended.xml']) {
      const xml = zip.readTextOrNull(name);
      if (!xml) continue;
      for (const m of xml.matchAll(/\bw1[45]:paraId(?:Parent)?="([0-9A-Fa-f]{8})"/g)) reserved.add(m[1].toUpperCase());
    }
    return { taken, reserved };
  }

  /**
   * Writes the ids of the paragraphs of one header or footer part into the part, so an edit that moves its paragraphs
   * (a new paragraph before them, a tracked replacement) does not change the ids callers were given. Does nothing when
   * every paragraph already carries its id, or the part does not exist.
   */
  public pinHeaderFooterParagraphIds(partPath: string): void {
    const zip = this.getZipAdapter();
    const xml = zip.readTextOrNull(partPath);
    if (!xml) return;
    const listed = NOTE_PARTS.includes(partPath) ? this.getNoteParagraphIds() : this.getHeaderFooterParagraphIds();
    const ids = listed.find((p) => p.part === partPath)?.ids;
    if (!ids) return;
    const stamped = stampPartParagraphIds(xml, ids);
    if (stamped !== xml) zip.writeText(partPath, stamped);
  }

  /**
   * The id of every paragraph of the headers and footers, part by part, one id per `w:p` in document order. An id the
   * paragraph carries and nothing else uses is kept; the others get an id made from the part and the position, so the
   * same file gives the same ids on every read and an edit of the text of a paragraph does not change its id. Ids are
   * unique across the body and all these parts.
   */
  public getHeaderFooterParagraphIds(): PartParagraphIds[] {
    const zip = this.getZipAdapter();
    const parts: { name: string; xml: string }[] = [];
    for (const name of idPartNames(zip.entryNames?.() ?? [])) {
      const xml = zip.readTextOrNull(name);
      if (xml) parts.push({ name, xml });
    }
    const { taken, reserved } = this.paragraphIdsInUse();
    return assignPartParagraphIds(parts, taken, reserved);
  }

  /** The id of every paragraph of the footnotes and endnotes, as `getHeaderFooterParagraphIds` gives them for headers and footers. */
  public getNoteParagraphIds(): PartParagraphIds[] {
    const zip = this.getZipAdapter();
    const parts = NOTE_PARTS.flatMap((name) => {
      const xml = zip.readTextOrNull(name);
      return xml ? [{ name, xml }] : [];
    });
    if (parts.length === 0) return [];
    const { taken } = this.paragraphIdsInUse();
    for (const part of this.getHeaderFooterParagraphIds()) for (const id of part.ids) taken.add(id);
    return assignPartParagraphIds(parts, taken);
  }

  /**
   * Live duplicate-paraId scan (load-time AND edit-introduced duplicates —
   * no load-time state to go stale). Powers the save-guard refusal and the
   * `validateOOXML` ok:false mapping.
   */
  public getDuplicateParaIds(): DuplicateParaId[] {
    try {
      const found = findDuplicateParaIds(this.documentDom);
      // A header or footer paragraph that carries an id the body, or an earlier header or footer paragraph, already has.
      for (const part of this.getHeaderFooterParagraphIds()) {
        for (const dup of part.duplicates) {
          found.push({ paraId: dup.paraId, count: 2, xPaths: [`${part.part}:/w:p[${dup.index + 1}]`] });
        }
      }
      return found;
    } catch {
      return [];
    }
  }

  /**
   * Gives every repeated w14:paraId paragraph after the first a new unique id and
   * returns one log line per change (xPath, old id, new id). The first paragraph
   * of a group keeps its id, and so does the other branch of a mirrored
   * mc:AlternateContent text box. Ids come from the same generator as minted
   * ids, seeded by the old id and the paragraph position, so two runs give the
   * same result. Only word/document.xml is scanned, as the guard is. Returns an
   * empty list, and changes nothing, when there is nothing to renumber.
   */
  public renumberDuplicateParaIds(): string[] {
    const todo = findParagraphsToRenumber(this.documentDom);
    const partLog: string[] = [];
    const partDuplicates = this.getHeaderFooterParagraphIds().filter((p) => p.duplicates.length > 0);
    if (partDuplicates.length > 0) {
      const zip = this.getZipAdapter();
      for (const part of partDuplicates) {
        const xml = zip.readTextOrNull(part.part);
        if (!xml) continue;
        zip.writeText(part.part, stampPartParagraphIds(xml, part.ids));
        for (const dup of part.duplicates) partLog.push(`Renumbered duplicate w14:paraId "${dup.paraId}" to "${part.ids[dup.index]}" at ${part.part}:/w:p[${dup.index + 1}]`);
      }
    }
    if (todo.length === 0) {
      if (partLog.length > 0) this.lastParaIdRenumbering = partLog;
      return partLog;
    }
    const used = new Set<string>();
    const paras = this.documentDom.getElementsByTagName('w:p');
    for (let i = 0; i < paras.length; i++) {
      const v = (paras[i] as unknown as Element).getAttribute?.('w14:paraId');
      if (v) used.add(v.toUpperCase());
    }
    const log: string[] = [];
    for (const item of todo) {
      let id: string;
      let attempt = 0;
      do {
        id = generateValidParaId(`renumber_${item.paraId}_${item.xPath}`, attempt);
        attempt++;
      } while (used.has(id.toUpperCase()));
      used.add(id.toUpperCase());
      item.element.setAttributeNS(W14_NS, 'w14:paraId', id);
      const sessionId = item.element.getAttribute('data-astra-id');
      if (sessionId) {
        item.element.setAttribute('data-astra-id', id);
        if (this.nodeMap.get(sessionId) === item.element) this.nodeMap.delete(sessionId);
        this.nodeMap.set(id, item.element);
      }
      log.push(`Renumbered duplicate w14:paraId "${item.paraId}" to "${id}" at ${item.xPath}`);
    }
    log.push(...partLog);
    this.lastParaIdRenumbering = log;
    return log;
  }

  /**
   * Fail-closed duplicate-paraId refusal for the save path. A repeated
   * native id ships downstream merge/migration collisions no tool would
   * name, so byte-production refuses while open/inspect keep working
   * (Word tolerates duplicates on read). The corpus carries zero
   * duplicates, so only crafted/anomalous inputs newly refuse.
   */
  private assertNoDuplicateParaIds(): void {
    const dups = this.getDuplicateParaIds();
    if (dups.length === 0) return;
    const shown = dups.slice(0, 5).map((d) => {
      const at = d.xPaths.slice(0, 3).join(', ');
      const more = d.xPaths.length > 3 ? ` (+${d.xPaths.length - 3} more)` : '';
      return `duplicate w14:paraId "${d.paraId}" on ${d.count} paragraphs (at ${at}${more})`;
    });
    const tail = dups.length > 5 ? `; +${dups.length - 5} more duplicate ids` : '';
    const first = dups[0];
    const err = toError(
      'E_VALIDATION',
      `[OOXML Duplicate Guard] Export blocked: ${shown.join('; ')}${tail}`,
      `delete the repeat paragraph (session id ${first.paraId}_dup — see inspect_document) and reinsert its text for a fresh id, then retry save_document`
    );
    throw Object.assign(err, { astraGuard: 'duplicate-paraid' as SaveGuardKind, duplicates: dups });
  }

  /**
   * Dry-run preview of pending allowlist normalizations for the live
   * document DOM (clone-based, never mutates). Powers open/inspect
   * surfacing so operators see the healing a save would apply before any
   * bytes change. Empty when the document is already canonical.
   */
  public getPendingNormalizations(): string[] {
    try {
      return previewDocumentDom(this.documentDom);
    } catch {
      return [];
    }
  }

  public validateZipIntegrity(): { isValid: boolean; errors: string[]; warnings: string[] } {
    const errors: string[] = [];
    const warnings: string[] = [];
    const entries = this.zip.getEntries();

    for (const entry of entries) {
      const name = entry.entryName;
      // R-10: rogue entries are purged at save ingress, never validated or
      // read here (their bytes must not fail or pass the integrity gate).
      if (isRogueZipEntry(name) || isBlockedExecutableEntry(name)) continue;
      if (name.endsWith('.xml') || name.endsWith('.rels')) {
        const content = decodeXmlPart(readPartData(entry, name));
        try {
          let hasError = false;
          let errorMessage = '';
          const strictParser = new DOMParser({
            errorHandler: {
              // Non-blocking XML warnings ride the typed `warnings` channel
              // (same text as the removed console.warn); errors stay in `errors`.
              warning: (msg) => { warnings.push(`[OOXML Integrity Guard] XML warning (non-blocking): ${msg}`); },
              error: (msg) => { hasError = true; errorMessage += msg + '; '; },
              fatalError: (msg) => { hasError = true; errorMessage += msg + '; '; }
            }
          });
          const doc = strictParser.parseFromString(content, 'text/xml');
          const parserError = doc.getElementsByTagName('parsererror');
          if (hasError || parserError.length > 0) {
            errors.push(`XML Well-Formedness Error in ${name}: ${errorMessage || parserError[0]?.textContent || 'Invalid XML'}`);
          } else if (!doc.documentElement || !/^\s*</.test(content.replace(/^\uFEFF/, '')) || !/>\s*$/.test(content)) {
            // The parser is lenient: text with no element, or text before or after the root, parses without an error.
            errors.push(`XML Well-Formedness Error in ${name}: the part is not one XML element (no root element, or text outside it)`);
          }
        } catch (err: unknown) {
          let msg: string;
          if (err instanceof Error) msg = err.message !== '' ? err.message : String(err);
          else if (typeof err === 'object' && err !== null && 'message' in err && typeof (err as { message?: unknown }).message === 'string' && ((err as { message: string }).message !== '')) msg = (err as { message: string }).message;
          else msg = String(err);
          errors.push(`XML Parse Exception in ${name}: ${msg}`);
        }
      }
    }

    return { isValid: errors.length === 0, errors, warnings };
  }

  /**
   * Writes the document as a .docx package and returns its bytes.
   *
   * By default it refuses to write a document whose paragraph ids repeat, and it pins the zip times and the modified date so that the same document gives the same bytes.
   * Options: `validate: false` skips the repeated-id check. `skipValidation: true` also skips the XML integrity check. `duplicateParaIds: 'renumber'` repairs repeated ids instead of refusing.
   * `reproducible: false` uses the current time. The macro and XML external entity checks always run. For a check against the Office schema, use `validateDocxBuffer` on the result.
   *
   * @public
   */
  public rezip(astOrOptions?: DocumentAST | { skipValidation?: boolean; validate?: boolean; reproducible?: boolean; noReproducible?: boolean; duplicateParaIds?: DuplicateParaIdPolicy; ast?: DocumentAST }, options?: { skipValidation?: boolean; validate?: boolean; reproducible?: boolean; noReproducible?: boolean; duplicateParaIds?: DuplicateParaIdPolicy }): Buffer {
    // Backward-compatible arg resolution: supports rezip(), rezip({ skipValidation }),
    // rezip(ast), and rezip(ast, { skipValidation }). Deterministic by default;
    // explicit reproducible:false or noReproducible:true opts out to wall-clock.
    // Fail-closed by default: the duplicate-paraId guard below refuses output
    // with repeated ids. Whether the XML is schema-valid is the async validator's
    // job (`validateDocxBuffer`), not this synchronous method's. Explicit opt-outs
    // (performance-only escape hatches for callers that validate elsewhere):
    // `rezip({ validate: false })` skips the duplicate-paraId guard (integrity,
    // XXE, and macro gates still run); `skipValidation: true` skips all
    // validation (legacy broad opt-out).
    let ast: DocumentAST | undefined;
    let skipValidation = false;
    let explicitRepro: boolean | undefined;
    let explicitValidate: boolean | undefined;
    const readExplicit = (v: unknown): boolean | undefined =>
      v === true ? true : v === false ? false : undefined;
    if (astOrOptions && typeof astOrOptions === 'object' && 'sections' in astOrOptions && 'relationships' in astOrOptions) {
      ast = astOrOptions as DocumentAST;
      skipValidation = !!options?.skipValidation;
      explicitValidate = readExplicit((options as { validate?: unknown } | undefined)?.validate);
      explicitRepro = readExplicit(options?.reproducible);
      if (explicitRepro === undefined && (options as { noReproducible?: unknown } | undefined)?.noReproducible === true) explicitRepro = false;
    } else if (astOrOptions && typeof astOrOptions === 'object' && 'ast' in astOrOptions && (astOrOptions as { ast?: unknown }).ast) {
      ast = (astOrOptions as { ast: DocumentAST }).ast as DocumentAST;
      skipValidation = !!((astOrOptions as { skipValidation?: unknown }).skipValidation || options?.skipValidation);
      explicitValidate = readExplicit((astOrOptions as { validate?: unknown }).validate);
      if (explicitValidate === undefined) explicitValidate = readExplicit((options as { validate?: unknown } | undefined)?.validate);
      explicitRepro = readExplicit((astOrOptions as { reproducible?: unknown }).reproducible);
      if (explicitRepro === undefined) explicitRepro = readExplicit(options?.reproducible);
      if (explicitRepro === undefined && ((astOrOptions as { noReproducible?: unknown }).noReproducible === true || (options as { noReproducible?: unknown } | undefined)?.noReproducible === true)) explicitRepro = false;
    } else {
      skipValidation = !!((astOrOptions as { skipValidation?: boolean } | undefined)?.skipValidation || options?.skipValidation);
      explicitValidate = readExplicit((astOrOptions as { validate?: unknown } | undefined)?.validate);
      if (explicitValidate === undefined) explicitValidate = readExplicit((options as { validate?: unknown } | undefined)?.validate);
      explicitRepro = readExplicit((astOrOptions as { reproducible?: unknown } | undefined)?.reproducible);
      if (explicitRepro === undefined) explicitRepro = readExplicit(options?.reproducible);
      if (explicitRepro === undefined && ((astOrOptions as { noReproducible?: unknown } | undefined)?.noReproducible === true || (options as { noReproducible?: unknown } | undefined)?.noReproducible === true)) explicitRepro = false;
    }
    const reproducible = resolveReproducibleMode(explicitRepro);
    const skipContentGuards = skipValidation || explicitValidate === false;

    // Duplicate-paraId gate first: the live-DOM scan mutates zero state, so
    // refusal leaves the session untouched (verified: open/inspect/retry
    // keep working after a refused save).
    // With the renumber policy a repeated id is repaired (and logged) instead of refused.
    const policyOpt =
      (astOrOptions as { duplicateParaIds?: DuplicateParaIdPolicy } | undefined)?.duplicateParaIds ??
      options?.duplicateParaIds;
    const paraIdPolicy: DuplicateParaIdPolicy = policyOpt === 'renumber' || policyOpt === 'refuse' ? policyOpt : duplicateParaIdPolicy;
    this.lastParaIdRenumbering = [];
    const renumbered = !skipContentGuards && paraIdPolicy === 'renumber' ? this.renumberDuplicateParaIds() : [];
    if (!skipContentGuards) this.assertNoDuplicateParaIds();

    // R-10: save ingress drops rogue entries first, so the XXE sweep,
    // integrity guards, and output bytes below never see hostile parts.
    this.purgeRogueZipEntries();

    // Macro/active-content gate at save ingress: refuse-default throws
    // E_VALIDATION naming the parts (zero bytes change); allow preserves
    // them byte-identical; strip removes them before the sweep below.
    this.enforceMacroGate('save');

    // Fail-closed XXE sweep over every stored XML/rels part BEFORE integrity
    // validation or canonicalization: a DTD smuggled into an auxiliary part
    // (theme, chart, header, ...) can neither survive export nor be
    // normalized into something parseable downstream. The adjacent sweep
    // (XInclude/XSLT/stylesheet-PI) rides along: well-formed OOXML never
    // carries these shapes, so legit packages pass untouched.
    for (const entry of this.zip.getEntries()) {
      const name = entry.entryName;
      if (isRogueZipEntry(name) || isBlockedExecutableEntry(name)) continue;
      if (name.endsWith('.xml') || name.endsWith('.rels')) {
        const text = decodeXmlPart(readPartData(entry, name));
        assertNoXxe(text, name);
        assertNoXxeAdjacent(text, name);
      }
    }

    // 1. Automated Pre-Save XML Integrity Validation Guard on existing entries
    if (!skipValidation) {
      const validation = this.validateZipIntegrity();
      if (!validation.isValid) {
        throw toError('E_VALIDATION', `[OOXML Integrity Guard] Export blocked due to XML corruption:\n${validation.errors.join('\n')}`, 'repair the part XML or re-save the document in Word before retrying');
      }
    }

    // Allowlist normalizer (ooxml/normalize.ts): verified renames, whitelisted
    // default infills, and schema-sequence sorts run on the live DOMs BEFORE
    // canonicalization and the strict gate. Syntax errors already failed
    // closed in the integrity guard above.
    // Parts an edit changed are rewritten. A part no edit changed keeps its bytes, unless it holds markup the
    // schema does not allow: that is repaired and reported.
    const normalized: string[] = [...renumbered];
    const report = (name: string, lines: string[]) => {
      for (const line of lines) normalized.push(name === 'word/document.xml' ? line : `${name}: ${line}`);
    };

    // 2. Remove temporary 'data-astra-id' attributes and canonicalize XML according to ECMA-376
    report('word/document.xml', normalizeDocumentDom(this.documentDom));
    const documentRepairs: string[] = [];
    const documentXml = this.serializeDocument(documentRepairs);
    report('word/document.xml', documentRepairs);
    if (!this.isStoredPart('word/document.xml') || documentXml !== this.storedDoms.document) {
      this.zip.updateFile('word/document.xml', Buffer.from(documentXml, 'utf8'));
      this.storedDoms.document = documentXml;
      this.storedParts.delete('word/document.xml');
    }

    // 3. Canonicalize styles DOM if present
    if (this.stylesDom) {
      report('word/styles.xml', normalizeDocumentDom(this.stylesDom));
      const stylesRepairs: string[] = [];
      canonicalizeDocumentDom(this.stylesDom, this.authoredMarkup, stylesRepairs);
      report('word/styles.xml', stylesRepairs);
      const stylesXml = this.serializer.serializeToString(this.stylesDom);
      if (!this.isStoredPart('word/styles.xml') || stylesXml !== this.storedDoms.styles) {
        this.zip.updateFile('word/styles.xml', Buffer.from(stylesXml, 'utf8'));
        this.storedDoms.styles = stylesXml;
        this.storedParts.delete('word/styles.xml');
      }
    }

    // 4. Canonicalize the headers and footers
    const entries = this.zip.getEntries();
    // The ids the callers were given, read before any part is rewritten (a part that is saved carries all of them).
    const partIds = new Map<string, string[]>();
    try {
      for (const p of this.getHeaderFooterParagraphIds()) partIds.set(p.part, p.ids);
    } catch { /* ids are written on a later save */ }
    for (const entry of entries) {
      const name = entry.entryName;
      if (name.startsWith('word/') && (name.includes('header') || name.includes('footer')) && name.endsWith('.xml')) {
        const raw = entry.getData().toString('utf8');
        const part = normalizePartXml(name, raw);
        const repairs: string[] = [];
        let canon = canonicalizePartXml(part.xml, this.authoredMarkup, repairs);
        report(name, [...part.normalized, ...repairs]);
        if (this.isStoredPart(name) && part.normalized.length === 0 && repairs.length === 0) continue;
        const ids = partIds.get(name);
        if (ids) {
          const stamped = stampPartParagraphIds(part.xml, ids);
          if (stamped !== part.xml) canon = canonicalizePartXml(stamped, this.authoredMarkup, []);
        }
        this.zip.updateFile(name, Buffer.from(canon, 'utf8'));
        this.storedParts.delete(name);
      }
    }
    this.lastNormalizations = normalized;

    // 4b. PARSER-01: synchronize AST media + relationships into the package so
    // images added via RelationshipsManipulator.addMedia / executeImage survive
    // export even when the caller mutated only the AST (no direct zip write).
    if (ast) {
      this.syncMediaFilesToZip(ast);
      this.syncNumberingToZip(ast);
      this.syncRelationshipsToZip(ast);
      this.syncContentTypesToZip(ast);
      this.syncCorePropertiesToZip(ast);
      // Keep the cache pointing at the freshest explicit AST so a later bare
      // rezip() (prod save) still sees its numbering defs.
      this.lastAstForNumbering = ast;
    } else if (this.lastAstForNumbering) {
      // BX-03 route-around: production saves call bare rezip() with no AST, so
      // in-memory list defs would be dropped. Replay NUMBERING ONLY from the
      // cached getAST() reference (mutated in place by list.create). The aux
      // rel/content-type sync is scoped to the numbering part alone — full
      // media/rel merges are deliberately skipped to avoid resurrecting
      // deleted parts from a stale snapshot.
      try {
        this.syncNumberingToZip(this.lastAstForNumbering);
        this.syncNumberingRelAndContentTypeBare(this.lastAstForNumbering);
      } catch { /* numbering sync stays best-effort — document.xml already written */ }
    }

    // R-10: AST syncs above can stage new parts (e.g. media); purge again
    // so a blocked name staged mid-save cannot reach the output bytes.
    this.purgeRogueZipEntries();

    this.stampWordIdsInChangedParts();

    // Every part this save wrote declares the Word extensions it uses.
    for (const entry of this.zip.getEntries()) {
      const name = entry.entryName;
      if (!name.startsWith('word/') || !name.endsWith('.xml') || this.isStoredPart(name)) continue;
      const xml = entry.getData().toString('utf8');
      const declared = declareIgnorableExtensions(xml);
      if (declared !== xml) this.zip.updateFile(name, Buffer.from(declared, 'utf8'));
    }

    // 5. Automated Post-Assembly XML Integrity Validation Guard on all package entries
    if (!skipValidation) {
      const validation = this.validateZipIntegrity();
      if (!validation.isValid) {
        throw toError('E_VALIDATION', `[OOXML Integrity Guard] Export blocked due to XML corruption:\n${validation.errors.join('\n')}`, 'repair the part XML or re-save the document in Word before retrying');
      }
    }
    
    // Deterministic-by-default: pin timestamps + docProps to one epoch;
    // opt-out (explicit false / env) restores wall-clock: zip entry times
    // stamped to now, docProps preserved, deterministic revision/comment
    // stamps plus pinned cover dates rewritten to now. Entry order and
    // sequential IDs stay deterministic either way.
    if (reproducible) {
      const stamp = resolveDeterministicZipDate();
      clampCorePropertiesDates(this.zip, stamp);
      clampZipEntryTimes(this.zip, stamp);
    } else {
      try {
        clampZipEntryTimes(this.zip, new Date());
      } catch { /* best-effort — never block save */ }
      this.unpinDeterministicRevisionDates();
    }
    const bytes = this.zip.toBuffer();
    this.rememberStoredParts();
    return bytes;
  }

  /**
   * Save-layer unpin: rewrite already-minted deterministic w:date stamps to
   * wall-clock so an explicit reproducible:false at rezip fully unpins even
   * when the edits were minted under the deterministic default. Only stamps
   * equal to a deterministic value (1980 fallback or current
   * SOURCE_DATE_EPOCH, both revision + comment shapes) are rewritten;
   * explicit user dates and historical stamps are preserved verbatim.
   * Pinned cover dates (1980 fallback or current epoch locale text) are
   * rewritten the same way via the cover deterministic path. Single now for
   * the whole save (revision/cover dates use now, per guide).
   */
  private unpinDeterministicRevisionDates(): void {
    let nowIso: string;
    let nowCover: string;
    try {
      const now = new Date();
      nowIso = now.toISOString();
      nowCover = now.toLocaleDateString('en-US', { month: 'long', day: 'numeric', year: 'numeric' });
    } catch {
      return;
    }
    const nowCommentIso = nowIso.replace(/\.\d{3}Z$/, 'Z');
    let pinIsos: Set<string>;
    try {
      const current = resolveDeterministicZipDate().toISOString();
      const fallback = new Date(Date.UTC(1980, 0, 1, 0, 0, 0)).toISOString();
      pinIsos = new Set<string>([
        current,
        current.replace(/\.\d{3}Z$/, 'Z'),
        fallback,
        fallback.replace(/\.\d{3}Z$/, 'Z'),
      ]);
    } catch {
      return;
    }
    try {
      let datesChanged = false;
      for (const tag of ['w:ins', 'w:del']) {
        const list = this.documentDom.getElementsByTagName(tag);
        const els: Element[] = [];
        for (let i = 0; i < list.length; i++) els.push(list[i] as Element);
        for (const el of els) {
          const v = el.getAttribute?.('w:date');
          if (v && pinIsos.has(v)) {
            el.setAttribute('w:date', nowIso);
            datesChanged = true;
          }
        }
      }
      // The document was written from the same DOM a moment ago; write it again only if a date changed.
      if (datesChanged) {
        try {
          this.zip.updateFile('word/document.xml', Buffer.from(this.serializeDocument(), 'utf8'));
        } catch { /* best-effort — never block save */ }
      }
    } catch { /* best-effort — never block save */ }
    try {
      const adapter = this.getZipAdapter();
      for (const part of ['word/comments.xml', 'word/commentsExtended.xml']) {
        let xml: string | null = null;
        try {
          xml = adapter.readTextOrNull(part);
        } catch {
          continue;
        }
        if (!xml) continue;
        let out = xml;
        for (const pin of pinIsos) {
          if (!pin) continue;
          const needle = `w:date="${pin}"`;
          if (out.includes(needle)) {
            const isCommentShape = /\.\d{3}Z$/.test(pin) === false;
            out = out.split(needle).join(`w:date="${isCommentShape ? nowCommentIso : nowIso}"`);
          }
        }
        if (out !== xml) {
          try {
            adapter.writeText(part, out);
          } catch { /* best-effort */ }
        }
      }
    } catch { /* best-effort */ }
    try {
      const fmt = { month: 'long', day: 'numeric', year: 'numeric' } as const;
      const pins = new Set<string>();
      try {
        pins.add(resolveDeterministicZipDate().toLocaleDateString('en-US', fmt));
        pins.add(new Date(Date.UTC(1980, 0, 1, 0, 0, 0)).toLocaleDateString('en-US', fmt));
      } catch { /* best-effort */ }
      if (pins.size > 0 && nowCover && ![...pins].includes(nowCover)) {
        let touched = false;
        const texts = this.documentDom.getElementsByTagName('w:t');
        for (let i = 0; i < texts.length; i++) {
          const t = texts[i] as Element;
          const cur = t.textContent || '';
          if (!cur) continue;
          for (const pin of pins) {
            if (pin && cur.includes(pin)) {
              let coverScoped = false;
              try {
                let anc: Node | null = t.parentNode;
                while (anc) {
                  if (anc.nodeType === 1 && (anc as Element).tagName === 'w:p') {
                    const v = (anc as Element).getAttribute?.('data-astra-id') || '';
                    if (typeof v === 'string' && v.includes('cover_')) coverScoped = true;
                    break;
                  }
                  anc = anc.parentNode;
                }
              } catch { /* best-effort */ }
              if (!coverScoped) continue;
              t.textContent = cur.split(pin).join(nowCover);
              touched = true;
              break;
            }
          }
        }
        if (touched) {
          try {
            this.zip.updateFile('word/document.xml', Buffer.from(this.serializeDocument(), 'utf8'));
          } catch { /* best-effort — never block save */ }
        }
      }
    } catch { /* best-effort — never block save */ }
  }

  /**
   * E2 (F-2/F-3 companion): reconcile core-properties on the explicit-AST
   * rezip path. Create-if-absent when the part is missing (headless engine
   * use); otherwise merge any in-memory AST core fields that DIFFER from the
   * part (unknown siblings preserved verbatim). Never lets a stale part
   * silently clobber live AST edits. Loud (fail-closed): malformed/XXE parts
   * and adapter write failures throw instead of being swallowed.
   */
  private syncCorePropertiesToZip(ast: DocumentAST): void {
    const adapter = this.getZipAdapter();
    const existing = adapter.readTextOrNull('docProps/core.xml');
    if (!existing) {
      const meta = ast?.metadata as Record<string, unknown> | undefined;
      if (!meta) return;
      const hasAny = ['title', 'creator', 'subject', 'description', 'keywords',
        'category', 'lastModifiedBy', 'revision', 'created', 'modified']
        .some((k) => meta[k] !== undefined);
      if (!hasAny) return;
      new CorePropertiesManipulator(ast, adapter).update({});
      return;
    }
    // Reconcile (a): diff AST vs part; merge differing in-memory fields in.
    const partMeta = parseCorePropertiesXml(existing);
    const astMeta = (ast?.metadata ?? {}) as Record<string, unknown>;
    const sameValue = (a: unknown, b: unknown): boolean => {
      if (a === undefined || b === undefined) return a === b;
      if (a instanceof Date || b instanceof Date) {
        const ta = a instanceof Date ? a.getTime() : new Date(String(a)).getTime();
        const tb = b instanceof Date ? b.getTime() : new Date(String(b)).getTime();
        if (Number.isNaN(ta) || Number.isNaN(tb)) return String(a) === String(b);
        return ta === tb;
      }
      return a === b;
    };
    const patch: Record<string, unknown> = {};
    for (const k of ['title', 'creator', 'subject', 'description', 'keywords',
      'category', 'lastModifiedBy', 'revision', 'created', 'modified'] as const) {
      const v = astMeta[k];
      if (v === undefined) continue;
      if (!sameValue(v, (partMeta as Record<string, unknown>)[k])) {
        (patch as Record<string, unknown>)[k] = v;
      }
    }
    if (Object.keys(patch).length === 0) return;
    new CorePropertiesManipulator(ast, adapter).update(
      patch as unknown as Parameters<CorePropertiesManipulator['update']>[0]
    );
  }

  /**
   * PARSER-01: write every AST media buffer to word/media/*. Uses getEntry to
   * decide between updateFile (overwrite) and addFile (new part). Never deletes
   * existing media, so a stale/empty ast.mediaFiles cannot drop original images.
   */
  private syncMediaFilesToZip(ast: DocumentAST): void {
    const mediaFiles = ast.mediaFiles;
    if (!mediaFiles) return;
    this.invalidateMediaCache();
    for (const [fileName, data] of Object.entries(mediaFiles)) {
      if (!fileName || !data) continue;
      const buf = Buffer.isBuffer(data) ? data : Buffer.from(data as unknown as Uint8Array);
      let zipPath: string;
      if (fileName.startsWith('word/media/')) zipPath = fileName;
      else if (fileName.startsWith('media/')) zipPath = `word/${fileName}`;
      else if (fileName.startsWith('word/')) zipPath = fileName;
      else zipPath = `word/media/${fileName}`;
      // Path-traversal guard (mirrors sanitizePath without throwing mid-export).
      const normalized = zipPath.replace(/\\/g, '/');
      if (normalized.includes('..') || normalized.startsWith('/') || /^[a-zA-Z]:/.test(normalized)) continue;
      if (this.zip.getEntry(zipPath)) {
        this.zip.updateFile(zipPath, buf);
      } else {
        this.zip.addFile(zipPath, buf);
      }
    }
  }

  /**
   * BX-03: writes ast.numbering back to word/numbering.xml so list.create
   * definitions survive save/reload (previously minted in-memory only and
   * silently dropped by rezip). No-op when the AST holds no numbering
   * definitions — documents without lists gain no spurious part. Ensures the
   * numbering relationship + content-type override alongside the part
   * (syncRelationshipsToZip/syncContentTypesToZip pick the rel up from the
   * AST map on the same pass).
   *
   * D1R2-1 (orphan prune, parser-side; numbering.ts untouched — owned by
   * another batch): a payload whose concrete nums reference NO existing
   * abstract (e.g. concreteNum deleted, abstract remains) is an orphan part.
   * Null/orphan now means PRUNE, not "leave the zip alone": a previous save
   * may have written numbering.xml + its rel + its content-type override,
   * which would otherwise linger as dangling references. pruneNumberingFromZip
   * removes all three so the package stays clean.
   */
  private syncNumberingToZip(ast: DocumentAST): void {
    // The part is as it was read and no definition changed: leave its bytes alone.
    if (new NumberingManipulator(ast).isUnchangedSincePartWasRead(this.getZipAdapter().readTextOrNull('word/numbering.xml'))) {
      return;
    }
    let payload: string | null = null;
    try {
      payload = new NumberingManipulator(ast).serializeNumbering();
    } catch {
      payload = null;
    }
    // D1R2-1 orphan gate: non-empty maps but no live concrete→abstract link
    // must not persist (serializeNumbering only nulls on fully-empty maps).
    if (payload && !this.hasLiveNumberingForSync(ast)) payload = null;
    if (!payload) {
      this.pruneNumberingFromZip();
      return;
    }
    assertNoXxe(payload, 'word/numbering.xml');

    const numberingPath = 'word/numbering.xml';
    if (this.zip.getEntry(numberingPath)) {
      this.zip.updateFile(numberingPath, Buffer.from(payload, 'utf8'));
    } else {
      this.zip.addFile(numberingPath, Buffer.from(payload, 'utf8'));
    }

    const hasNumberingRel = Object.values(ast.relationships ?? {}).some(
      rel => rel?.type === NUMBERING_REL_TYPE
    );
    if (!hasNumberingRel) {
      try {
        new RelationshipsManipulator(ast).addRelationship(NUMBERING_REL_TYPE, 'numbering.xml');
      } catch { /* rel sync stays best-effort — the part itself is written */ }
    }
  }

  /**
   * D1R2-1 orphan prune: removes a stale word/numbering.xml part together
   * with its document rel(s) and its [Content_Types].xml Override. Runs when
   * the AST carries no live numbering (empty maps OR no concrete→abstract
   * link). Best-effort throughout: a prune failure must never block a save
   * whose document.xml was already written. Never throws.
   */
  private pruneNumberingFromZip(): void {
    // 1. Drop the part itself.
    try {
      const part = this.zip.getEntry('word/numbering.xml');
      if (part) this.zip.deleteFile(part);
    } catch { /* best-effort */ }
    // 2. Drop numbering-typed rels from word/_rels/document.xml.rels.
    try {
      const relsPath = 'word/_rels/document.xml.rels';
      const relsEntry = this.zip.getEntry(relsPath);
      if (relsEntry) {
        const raw = relsEntry.getData().toString('utf8');
        assertNoXxe(raw, relsPath);
        assertNoXxeAdjacent(raw, relsPath);
        const relsDoc = new DOMParser().parseFromString(raw, 'text/xml');
        if (relsDoc?.documentElement && relsDoc.getElementsByTagName('parsererror').length === 0) {
          const rels = relationshipElements(relsDoc);
          let dirty = false;
          for (const el of rels) {
            if ((el as Element).getAttribute('Type') === NUMBERING_REL_TYPE) {
              (el as Element).parentNode?.removeChild(el as Element);
              dirty = true;
            }
          }
          if (dirty) {
            this.zip.updateFile(relsPath, Buffer.from(this.serializer.serializeToString(relsDoc), 'utf8'));
          }
        }
      }
    } catch (e) {
      if (e instanceof Error && (/XXE|DTD|E_VALIDATION/.test(e.message))) throw e;
      /* best-effort */
    }
    // 3. Drop the numbering Override from [Content_Types].xml.
    try {
      const typesPath = '[Content_Types].xml';
      const typesEntry = this.zip.getEntry(typesPath);
      if (typesEntry) {
        const raw = typesEntry.getData().toString('utf8');
        assertNoXxe(raw, typesPath);
        assertNoXxeAdjacent(raw, typesPath);
        const typesDoc = new DOMParser().parseFromString(raw, 'text/xml');
        if (typesDoc?.documentElement && typesDoc.getElementsByTagName('parsererror').length === 0) {
          const overrides = Array.from(typesDoc.getElementsByTagName('Override'));
          let dirty = false;
          for (const ov of overrides) {
            if ((ov as Element).getAttribute('PartName') === '/word/numbering.xml') {
              (ov as Element).parentNode?.removeChild(ov as Element);
              dirty = true;
            }
          }
          if (dirty) {
            this.zip.updateFile(typesPath, Buffer.from(this.serializer.serializeToString(typesDoc), 'utf8'));
          }
        }
      }
    } catch (e) {
      if (e instanceof Error && (/XXE|DTD|E_VALIDATION/.test(e.message))) throw e;
      /* best-effort */
    }
  }

  /**
   * D1R2-1 gate shared by part/rel/CT sync (implemented here so
   * numbering.ts stays untouched): true iff at least one concrete w:num
   * references an existing w:abstractNum via w:abstractNumId/@w:val. Only
   * live numbering earns a part, a rel, or a content-type Override.
   */
  private hasLiveNumberingForSync(ast: DocumentAST): boolean {
    return hasLiveNumberingForSync(ast);
  }

  /**
   * BX-03 bare-rezip companion: ensures the numbering relationship + its
   * content-type override exist in the zip WITHOUT merging the rest of the
   * cached AST's relationships/media (which may be stale vs direct zip writes
   * such as hyperlink/comment ops). Scoped to the single numbering part:
   * - if any numbering-typed rel already exists in document.xml.rels, do
   *   nothing (the part is already reachable; avoids duplicate rels);
   * - otherwise upsert the AST's numbering rel entry (Id/Type/Target) once;
   * - ensure [Content_Types].xml carries the numbering Override.
   * No-op when the cached AST holds no numbering rel or the numbering part was
   * never written (documents without lists stay untouched).
   */
  private syncNumberingRelAndContentTypeBare(ast: DocumentAST): void {
    try {
      if (!this.zip.getEntry('word/numbering.xml')) return;
      let numberingRId: string | null = null;
      let numberingTarget: string | null = null;
      for (const [rId, rel] of Object.entries(ast.relationships ?? {})) {
        if (rel?.type === NUMBERING_REL_TYPE && rel?.target) {
          numberingRId = rId;
          numberingTarget = rel.target;
          break;
        }
      }
      if (!numberingRId || !numberingTarget) return;

      const relsPath = 'word/_rels/document.xml.rels';
      const relsEntry = this.zip.getEntry(relsPath);
      if (relsEntry) {
        const lenientParser = new DOMParser();
        let relsDoc: Document | null = null;
        const rawRels = relsEntry.getData().toString('utf8');
        assertNoXxe(rawRels, relsPath);
        assertNoXxeAdjacent(rawRels, relsPath);
        try {
          const parsed = lenientParser.parseFromString(rawRels, 'text/xml');
          if (parsed?.documentElement && parsed.getElementsByTagName('parsererror').length === 0) {
            relsDoc = parsed;
          }
        } catch { relsDoc = null; }
        if (relsDoc) {
          const root = relsDoc.documentElement;
          const existing = relationshipElements(root);
          let hasNumberingType = false;
          let hasExactId = false;
          for (const el of existing) {
            const t = (el as Element).getAttribute('Type') || '';
            const id = (el as Element).getAttribute('Id') || '';
            if (t === NUMBERING_REL_TYPE) hasNumberingType = true;
            if (id === numberingRId) hasExactId = true;
          }
          if (!hasNumberingType && !hasExactId) {
            const created = createRelationshipElement(relsDoc);
            created.setAttribute('Id', numberingRId);
            created.setAttribute('Type', NUMBERING_REL_TYPE);
            created.setAttribute('Target', numberingTarget);
            root.appendChild(created);
            this.zip.updateFile(relsPath, Buffer.from(this.serializer.serializeToString(relsDoc), 'utf8'));
          }
        }
      }

      const typesPath = '[Content_Types].xml';
      const typesEntry = this.zip.getEntry(typesPath);
      if (!typesEntry) return;
      const rawTypesBare = typesEntry.getData().toString('utf8');
      assertNoXxe(rawTypesBare, typesPath);
      assertNoXxeAdjacent(rawTypesBare, typesPath);
      try {
        const parsed = new DOMParser().parseFromString(rawTypesBare, 'text/xml');
        if (!parsed?.documentElement || parsed.getElementsByTagName('parsererror').length > 0) return;
        const root = parsed.documentElement;
        const partName = '/word/numbering.xml';
        const expectedCt = 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml';
        const overrides = Array.from(root.getElementsByTagName('Override'));
        let found = false;
        for (const ov of overrides) {
          if ((ov as Element).getAttribute('PartName') === partName) {
            found = true;
            if ((ov as Element).getAttribute('ContentType') !== expectedCt) {
              (ov as Element).setAttribute('ContentType', expectedCt);
              this.zip.updateFile(typesPath, Buffer.from(this.serializer.serializeToString(parsed), 'utf8'));
            }
            break;
          }
        }
        if (!found) {
          const created = parsed.createElement('Override');
          created.setAttribute('PartName', partName);
          created.setAttribute('ContentType', expectedCt);
          root.appendChild(created);
          this.zip.updateFile(typesPath, Buffer.from(this.serializer.serializeToString(parsed), 'utf8'));
        }
      } catch { /* content-type hardening stays best-effort */ }
    } catch { /* bare numbering aux never blocks save */ }
  }

  /**
   * PARSER-01: upsert every AST relationship into word/_rels/document.xml.rels.
   * Merges into the existing rels part (never wipes entries missing from a stale
   * AST). No-op when ast.relationships is empty so bare rezip() calls are safe.
   */
  private syncRelationshipsToZip(ast: DocumentAST): void {
    const rels = ast.relationships;
    if (!rels || Object.keys(rels).length === 0) return;
    const relsPath = 'word/_rels/document.xml.rels';
    const lenientParser = new DOMParser();
    let relsDoc: Document | null = null;
    const existingEntry = this.zip.getEntry(relsPath);
    if (existingEntry) {
      const raw = existingEntry.getData().toString('utf8');
      assertNoXxe(raw, relsPath);
      assertNoXxeAdjacent(raw, relsPath);
      try {
        const parsed = lenientParser.parseFromString(raw, 'text/xml');
        if (parsed?.documentElement && parsed.getElementsByTagName('parsererror').length === 0) {
          relsDoc = parsed;
        }
      } catch {
        relsDoc = null;
      }
    }
    if (!relsDoc) {
      relsDoc = lenientParser.parseFromString(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`,
        'text/xml'
      );
    }
    const root = relsDoc.documentElement;
    const existingById = new Map<string, Element>();
    const existingNodes = relationshipElements(root);
    for (let i = 0; i < existingNodes.length; i++) {
      const el = existingNodes[i] as Element;
      const id = el.getAttribute('Id');
      if (id) existingById.set(id, el);
    }
    // D1R2-1: never (re)stamp a numbering rel when the AST holds no live
    // numbering — the part was pruned, so the rel would dangle.
    const liveNumbering = this.hasLiveNumberingForSync(ast);
    for (const [rId, rel] of Object.entries(rels)) {
      if (!rId || !rel?.type || !rel?.target) continue;
      if (!liveNumbering && rel.type === NUMBERING_REL_TYPE) continue;
      const current = existingById.get(rId);
      if (current) {
        current.setAttribute('Type', rel.type);
        current.setAttribute('Target', rel.target);
        if (rel.targetMode === 'External') {
          current.setAttribute('TargetMode', 'External');
        } else if (current.hasAttribute('TargetMode')) {
          current.removeAttribute('TargetMode');
        }
      } else {
        const created = createRelationshipElement(relsDoc);
        created.setAttribute('Id', rId);
        created.setAttribute('Type', rel.type);
        created.setAttribute('Target', rel.target);
        if (rel.targetMode === 'External') {
          created.setAttribute('TargetMode', 'External');
        }
        root.appendChild(created);
        existingById.set(rId, created);
      }
    }
    const serialized = this.serializer.serializeToString(relsDoc);
    if (this.zip.getEntry(relsPath)) {
      this.zip.updateFile(relsPath, Buffer.from(serialized, 'utf8'));
    } else {
      this.zip.addFile(relsPath, Buffer.from(serialized, 'utf8'));
    }
  }

  /**
   * PARSER-01: ensure [Content_Types].xml covers parts referenced by the AST.
   * Mirrors backend/operations/image.ts (Default per image extension) and
   * backend/manipulators/chart3d.ts (Override per chart/header part).
   */
  private syncContentTypesToZip(ast: DocumentAST): void {
    const hasMedia = ast.mediaFiles && Object.keys(ast.mediaFiles).length > 0;
    const hasRels = ast.relationships && Object.keys(ast.relationships).length > 0;
    if (!hasMedia && !hasRels) return;
    const typesPath = '[Content_Types].xml';
    const typesEntry = this.zip.getEntry(typesPath);
    if (!typesEntry) return;
    const lenientParser = new DOMParser();
    let typesDoc: Document;
    const rawTypes = typesEntry.getData().toString('utf8');
    assertNoXxe(rawTypes, typesPath);
    assertNoXxeAdjacent(rawTypes, typesPath);
    try {
      const parsed = lenientParser.parseFromString(rawTypes, 'text/xml');
      if (!parsed?.documentElement || parsed.getElementsByTagName('parsererror').length > 0) return;
      typesDoc = parsed;
    } catch {
      return;
    }
    const root = typesDoc.documentElement;
    let dirty = false;

    const ensureDefault = (ext: string, contentType: string) => {
      const defaults = Array.from(root.getElementsByTagName('Default'));
      for (const def of defaults) {
        // Package extensions are not case sensitive: Default Extension="PNG" already covers .png.
        if ((def as Element).getAttribute('Extension')?.toLowerCase() === ext.toLowerCase()) return;
      }
      const created = typesDoc.createElement('Default');
      created.setAttribute('Extension', ext);
      created.setAttribute('ContentType', contentType);
      root.appendChild(created);
      dirty = true;
    };

    const ensureOverride = (partName: string, contentType: string) => {
      const overrides = Array.from(root.getElementsByTagName('Override'));
      for (const ov of overrides) {
        const el = ov as Element;
        if (el.getAttribute('PartName') === partName) {
          if (el.getAttribute('ContentType') !== contentType) {
            el.setAttribute('ContentType', contentType);
            dirty = true;
          }
          return;
        }
      }
      const created = typesDoc.createElement('Override');
      created.setAttribute('PartName', partName);
      created.setAttribute('ContentType', contentType);
      root.appendChild(created);
      dirty = true;
    };

    const IMAGE_CONTENT_TYPES: Record<string, string> = {
      png: 'image/png',
      jpeg: 'image/jpeg',
      jpg: 'image/jpeg',
      gif: 'image/gif',
      webp: 'image/webp',
      bmp: 'image/bmp',
      tif: 'image/tiff',
      tiff: 'image/tiff',
      svg: 'image/svg+xml',
      ico: 'image/x-icon',
      emf: 'image/x-emf',
      wmf: 'image/x-wmf'
    };

    if (hasMedia) {
      for (const fileName of Object.keys(ast.mediaFiles)) {
        const match = fileName.toLowerCase().match(/\.([a-z0-9]+)$/);
        if (!match) continue;
        const ext = match[1];
        const contentType = IMAGE_CONTENT_TYPES[ext] || `image/${ext}`;
        ensureDefault(ext, contentType);
      }
    }

    if (hasRels) {
      // D1R2-1: an orphaned numbering rel lingering in the AST map must not
      // earn a content-type Override for a part that was pruned.
      const liveNumbering = this.hasLiveNumberingForSync(ast);
      for (const rel of Object.values(ast.relationships)) {
        if (!rel?.type || !rel?.target) continue;
        if (!liveNumbering && rel.type === NUMBERING_REL_TYPE) continue;
        // Image targets are covered by Default entries above.
        if (rel.type.endsWith('/image') || rel.target.startsWith('media/') || rel.target.includes('/media/')) continue;
        const contentType = contentTypeForRelationship(rel.type, rel.target);
        if (!contentType) continue;
        const partName = partNameForRelationshipTarget(rel.target);
        if (!partName) continue;
        ensureOverride(partName, contentType);
      }
    }

    if (dirty) {
      const serialized = this.serializer.serializeToString(typesDoc);
      this.zip.updateFile(typesPath, Buffer.from(serialized, 'utf8'));
    }
  }

  /**
   * Checks this document against the Office schema, with the validator package, and returns the result. A document that a save guard would refuse, such as one with repeated paragraph ids,
   * comes back as `{ ok: false }` with the reason, in the same shape as a schema error. A macro, an XML external entity or a corrupt package still throws.
   *
   * @public
   */
  public async validateOOXML(options?: { officeVersion?: OfficeVersion; maxErrors?: number; duplicateParaIds?: DuplicateParaIdPolicy }): Promise<ValidationResult> {
    let buf: Buffer;
    try {
      buf = options?.duplicateParaIds ? this.rezip({ duplicateParaIds: options.duplicateParaIds }) : this.rezip();
    } catch (err) {
      const mapped = guardFailureToValidationErrors(err);
      if (mapped) return { ok: false, errors: mapped } as unknown as ValidationResult;
      throw err;
    }
    return await validateDocxBuffer(buf, options);
  }

  /**
   * Accepts or rejects every tracked change in the document, and says what it did.
   *
   * @public
   */
  public applyTrackedChanges(mode: 'accept' | 'reject'): RevisionResolution {
    return this.resolvePackageRevisions(mode);
  }

  public getStylesDom(): Document | null {
    return this.stylesDom;
  }

  public getStylePalette(): StylePalette {
    if (!this.stylesDom) {
      return {
        primaryFont: 'Calibri',
        brandColors: [],
        availableStyles: [],
        headingStyles: []
      };
    }
    return extractStylePalette(this.stylesDom);
  }

  // Package parts are always read from the current zip bytes. A stored copy would
  // go stale whenever another operation edits a part or a batch rolls back.
  private revisionPartNames(): string[] {
    const names = new Set<string>();
    // Header/footer and note parts can have custom package names. Select them
    // from content types as well as conventional names, without parsing
    // unrelated styles, themes or numbering earlier than their own gates.
    const types = this.getZipAdapter().readTextOrNull('[Content_Types].xml');
    if (types) {
      assertNoXxe(types, '[Content_Types].xml');
      const dom = this.parser.parseFromString(types, 'text/xml');
      for (const override of Array.from(dom.getElementsByTagNameNS('http://schemas.openxmlformats.org/package/2006/content-types', 'Override'))) {
        const type = override.getAttribute('ContentType') ?? '';
        const part = override.getAttribute('PartName') ?? '';
        if (/wordprocessingml\.(header|footer|footnotes|endnotes)\+xml$/i.test(type) && part.startsWith('/word/')) {
          names.add(part.slice(1));
        }
      }
    }
    for (const entry of this.zip.getEntries()) {
      if (!entry.isDirectory && /^word\/(?:header[^/]*|footer[^/]*|footnotes|endnotes)\.xml$/i.test(entry.entryName)) names.add(entry.entryName);
    }
    return [...names].filter(name => !!this.zip.getEntry(name));
  }

  private revisionPartDom(name: string): Document {
    const xml = this.zip.getEntry(name)!.getData().toString('utf8');
    assertNoXxe(xml, name);
    return this.parser.parseFromString(xml, 'text/xml');
  }

  private maxPackageRevisionId(): number {
    let max = maxRevisionId(this.documentDom);
    for (const name of this.revisionPartNames()) max = Math.max(max, maxRevisionId(this.revisionPartDom(name)));
    return max;
  }

  public countPackageRevisions(): number {
    return countRevisions([this.documentDom, ...this.revisionPartNames().map(name => this.revisionPartDom(name))]);
  }

  private reviewParts(): {part: string; document: Document; nodeIdOf?: (el: Element) => string | undefined}[] {
    const ids = new Map<Element, string>();
    for (const [id, el] of this.nodeMap) ids.set(el, id);
    return [{part:'word/document.xml', document:this.documentDom, nodeIdOf:(el:Element) => {
      for (let node: globalThis.Node | null = el; node; node = node.parentNode) {
        const id = ids.get(node as Element);
        if (id) return id;
      }
      return undefined;
    }}, ...this.revisionPartNames().map(part => ({part, document:this.revisionPartDom(part)}))];
  }

  public listPackageRevisions(offset = 0, limit = 50) { return listRevisions(this.reviewParts(), {offset, limit}); }
  public readPackageRevision(id: number) { return readRevision(this.reviewParts(), id); }
  public listPackageComments() {
    const ids = new Map<Element, string>();
    for (const [id, element] of this.nodeMap) ids.set(element, id);
    const refMap = new Map<string, Element>();
    for (const el of Array.from(this.documentDom.getElementsByTagNameNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'commentReference'))) {
      const cid = el.getAttributeNS(el.namespaceURI!, 'id') || el.getAttribute('w:id');
      if (cid) refMap.set(cid, el);
    }
    return listComments(this.getZipAdapter()).map(comment => {
      const ref = refMap.get(String(comment.id));
      for (let node: globalThis.Node | null = ref ?? null; node; node = node.parentNode) {
        const nodeId = ids.get(node as Element);
        if (nodeId) return {...comment, nodeId};
      }
      return comment;
    });
  }

  /** The thread of a comment: its root and every reply below it. */
  private commentThreads(): Map<number, number[]> {
    return commentThreadMap(this.getZipAdapter());
  }

  /** True when every comment thread touched by these anchor ids has all of its comments among them. */
  private commentThreadsCovered(ids: number[]): boolean {
    return commentThreadsCoveredBy(this.commentThreads(), ids);
  }

  private deleteCommentsOfRemovedAnchors(ids: number[]): void {
    const wanted = new Set(ids);
    const zip = this.getZipAdapter();
    for (const [root, members] of this.commentThreads()) {
      if (members.some(member => wanted.has(member))) deleteCommentThread(zip, this.documentDom, root);
    }
    this.removeEmptyCommentParts();
  }

  /** Word drops the comment parts, their relationships and content types when the last comment goes. */
  private removeEmptyCommentParts(): void {
    const comments = this.zip.getEntry('word/comments.xml');
    if (!comments || /<w:comment[\s>]/.test(comments.getData().toString('utf8'))) return;
    const parts = ['comments', 'commentsExtended', 'commentsIds', 'commentsExtensible'].map(n => `${n}.xml`);
    for (const part of parts) if (this.zip.getEntry(`word/${part}`)) this.zip.deleteFile(`word/${part}`);
    const edit = (path: string, tag: string, attr: string, drop: (value: string) => boolean): void => {
      const entry = this.zip.getEntry(path);
      if (!entry) return;
      const dom = this.parser.parseFromString(entry.getData().toString('utf8'), 'text/xml');
      for (const el of Array.from(dom.getElementsByTagName(tag))) if (drop(el.getAttribute(attr) ?? '')) el.parentNode?.removeChild(el);
      this.zip.updateFile(path, Buffer.from(this.serializer.serializeToString(dom), 'utf8'));
    };
    edit('word/_rels/document.xml.rels', 'Relationship', 'Target', value => parts.includes(value.replace(/^\/?(word\/)?/, '')));
    edit('[Content_Types].xml', 'Override', 'PartName', value => parts.map(p => `/word/${p}`).includes(value));
    const ast = this.lastAstForNumbering;
    if (ast) for (const [id, rel] of Object.entries(ast.relationships)) if (parts.includes(rel.target.replace(/^\/?(word\/)?/, ''))) delete ast.relationships[id];
  }

  /**
   * Rejecting an inserted note reference or link leaves its note and its hyperlink relationship with nothing that uses them.
   * Word drops both when it saves; so does this.
   */
  private dropEntriesOfRejectedContent(): void {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const wid = (el: Element): string => el.getAttributeNS(W, 'id') ?? el.getAttribute('w:id') ?? '';
    for (const [part, tag, ref] of [['word/footnotes.xml', 'footnote', 'footnoteReference'], ['word/endnotes.xml', 'endnote', 'endnoteReference']] as const) {
      const entry = this.zip.getEntry(part);
      if (!entry) continue;
      const used = new Set(Array.from(this.documentDom.getElementsByTagNameNS(W, ref)).map(wid));
      const dom = this.parser.parseFromString(entry.getData().toString('utf8'), 'text/xml');
      let dropped = false;
      for (const note of Array.from(dom.getElementsByTagNameNS(W, tag))) {
        if (note.getAttributeNS(W, 'type') || note.getAttribute('w:type')) continue;
        if (!used.has(wid(note))) { note.parentNode?.removeChild(note); dropped = true; }
      }
      if (dropped) this.zip.updateFile(part, Buffer.from(this.serializer.serializeToString(dom), 'utf8'));
    }
    const relsPath = 'word/_rels/document.xml.rels';
    const rels = this.zip.getEntry(relsPath);
    if (!rels) return;
    const used = new Set(Array.from(this.documentDom.getElementsByTagNameNS(W, 'hyperlink')).map(el => el.getAttributeNS(R, 'id') ?? el.getAttribute('r:id') ?? ''));
    const dom = this.parser.parseFromString(rels.getData().toString('utf8'), 'text/xml');
    let dropped = false;
    for (const rel of Array.from(dom.getElementsByTagName('Relationship'))) {
      if (!(rel.getAttribute('Type') ?? '').endsWith('/hyperlink') || used.has(rel.getAttribute('Id') ?? '')) continue;
      rel.parentNode?.removeChild(rel);
      dropped = true;
      if (this.lastAstForNumbering) delete this.lastAstForNumbering.relationships[rel.getAttribute('Id') ?? ''];
    }
    if (dropped) this.zip.updateFile(relsPath, Buffer.from(this.serializer.serializeToString(dom), 'utf8'));
  }

  public resolvePackageRevisions(mode: 'accept' | 'reject', selector?: RevisionSelector): RevisionResolution {
    const oldIds = new Map<Element, string>();
    for (const [id, element] of this.nodeMap) oldIds.set(element, id);
    const parts = this.reviewParts();
    const selected = new Map<Document, Set<Element>>();
    if (selector) {
      const keys = [selector.ids !== undefined, selector.author !== undefined, selector.nodeId !== undefined].filter(Boolean).length;
      if (keys !== 1 || (selector.ids && !selector.ids.length)) throw new Error('E_VALIDATION: Select revisions by exactly one of ids, author or target.');
      if (selector.ids) for (const id of selector.ids) {
        const match = readRevision(parts, id);
        if (!match.group.length) throw new Error(`E_VALIDATION: Revision id ${id} was not found.`);
        if (match.ambiguous) throw new Error(`E_VALIDATION: Revision id ${id} is ambiguous in ${match.group.map(x => x.part).join(', ')}; select by author or node.`);
      }
      const target = selector.nodeId ? this.nodeMap.get(selector.nodeId) : undefined;
      if (selector.nodeId && !target) throw new Error(`E_VALIDATION: Node ${selector.nodeId} was not found.`);
      for (const {document} of parts) {
        const picked = new Set<Element>();
        for (const el of Array.from(document.getElementsByTagName('*'))) {
          if (el.namespaceURI !== 'http://schemas.openxmlformats.org/wordprocessingml/2006/main' || !REVISION_TAGS.includes(el.localName as typeof REVISION_TAGS[number])) continue;
          const id = el.getAttributeNS(el.namespaceURI, 'id');
          let inside = false;
          for (let n: globalThis.Node | null = el; n; n = n.parentNode) if (n === target) inside = true;
          if ((selector.ids && id !== '' && selector.ids.includes(Number(id))) || (selector.author !== undefined && el.getAttributeNS(el.namespaceURI, 'author') === selector.author) || (target && inside)) picked.add(el);
        }
        // An id stands for its whole change, as Accept and Reject in Word act on the change the cursor is in. A target
        // stands for the revisions inside that node only, as selecting text first does in Word; the mark that ends a
        // cell of an inserted or deleted row then stays with the row.
        const changes = selector.ids ? groupChanges(document) : [];
        for (let size = -1; size !== picked.size;) {
          size = picked.size;
          if (selector.ids) expandChangeSelection(changes, picked);
          expandMoveSelection(document, picked);
          expandCellSelection(document, picked);
          expandRowSelection(document, picked);
          expandContainedSelection(document, picked);
        }
        if (selector.nodeId) keepRowCellMarks(picked);
        selected.set(document, picked);
      }
      // Decision 8: chosen revisions (by id, by author or by node) are resolved all or nothing. A dry run on a copy of every part
      // finds the ones that cannot be resolved; then nothing is written and each is named, so the caller can resolve the others by id.
      const blockers: UnresolvedRevision[] = [];
      for (const {part, document} of parts) {
        const original = Array.from(document.getElementsByTagName('*'));
        const clone = document.cloneNode(true) as Document;
        const copy = Array.from(clone.getElementsByTagName('*'));
        const chosen = new Set(original.flatMap((el, i) => selected.get(document)?.has(el) ? [copy[i]] : []));
        if (!chosen.size) continue;
        const preview = resolveRevisions([clone], mode, {part, selected:chosen});
        for (const entry of preview.unresolved) blockers.push({...entry, part});
      }
      if (blockers.length) {
        const named = blockers.map(x => `${x.revisionId !== undefined ? `revision ${x.revisionId}` : 'a revision without an id'} (${x.kind}${x.nodeId ? `, node ${x.nodeId}` : ''}, ${x.part}): ${x.reason}`);
        const ids = blockers.flatMap(x => x.revisionId !== undefined ? [x.revisionId] : []);
        throw new Error(`E_VALIDATION: Selected revisions cannot be resolved safely, so none was ${mode === 'accept' ? 'accepted' : 'rejected'}: ${named.join('; ')}. Remedy: ${ids.length ? `${mode} the other revisions by id, leaving out ${ids.join(', ')}, and resolve those in Word` : `resolve these in Word, then ${mode} the others`}.`);
      }
    }
    const result: RevisionResolution = {resolved:0, resolvedIds:[], byKind:{}, unresolved:[]};
    for (const {part:name, document:dom, nodeIdOf} of parts) {
      const part = resolveRevisions([dom], mode, {part:name, nodeIdOf, commentsOk:ids => this.commentThreadsCovered(ids), ...(selector ? {selected:selected.get(dom)} : {})});
      for (const entry of part.unresolved) entry.part = name;
      if (part.resolved && name !== 'word/document.xml') this.zip.updateFile(name, Buffer.from(this.serializer.serializeToString(dom), 'utf8'));
      result.resolved += part.resolved;
      result.resolvedIds.push(...part.resolvedIds);
      result.unresolved.push(...part.unresolved);
      if (part.removedBookmarks) result.removedBookmarks = [...(result.removedBookmarks ?? []), ...part.removedBookmarks];
      if (part.removedComments) result.removedComments = [...(result.removedComments ?? []), ...part.removedComments];
      if (part.staleLinks) result.staleLinks = [...(result.staleLinks ?? []), ...part.staleLinks];
      for (const [kind, count] of Object.entries(part.byKind)) result.byKind[kind] = (result.byKind[kind] ?? 0) + count;
    }
    // Comments whose anchors went with a removed paragraph are deleted with their replies, as Word does.
    if (result.removedComments?.length) this.deleteCommentsOfRemovedAnchors(result.removedComments);
    if (mode === 'reject' && result.resolved) this.dropEntriesOfRejectedContent();
    // Structural resolution can detach paragraphs, rows or entire tables.
    // Rebuild the live map and carry IDs for surviving elements in the same DOM.
    this.assignStableIds();
    const renames = new Map<string, string>();
    const surviving = new Set<Element>();
    for (const [id, element] of this.nodeMap) {
      surviving.add(element);
      const previous = oldIds.get(element);
      if (previous && previous !== id) renames.set(id, previous);
    }
    const scopedBefore = new Set(this.cellScopedIds);
    if (this.reassignNodeIds(renames)) {
      this.cellScopedIds.clear();
      for (const id of scopedBefore) this.cellScopedIds.add(renames.get(id) ?? id);
    } else {
      result.idsMayHaveChanged = true;
    }
    result.removedNodeIds = [...oldIds].filter(([element]) => !surviving.has(element)).map(([, id]) => id);
    this._bumpNodePagesRevision();
    return result;
  }

  private nextTrackedChangeId(idFactory?: () => number): string {
    if (idFactory) return String(idFactory());
    if (this.lastAstForNumbering) return String(takeRevisionId(this.lastAstForNumbering));
    // Direct parser callers may edit before creating an AST. Their first edit
    // reserves IDs from the live package; normal engine operations use the AST.
    return String(takeRevisionId({nextChangeId: firstFreeRevisionId(this.maxPackageRevisionId())}));
  }

  public insertTrackedChange(targetNodeId: string, text: string, author: string = 'ASTra', date?: string, reproducible?: boolean, idFactory?: () => number): void {
    const target = this.nodeMap.get(targetNodeId);
    if (!target) {
      throw new Error(`Node with ID "${targetNodeId}" not found in document.`);
    }

    const stamp = date ?? deterministicRevisionIso(reproducible);
    const changeId = this.nextTrackedChangeId(idFactory);
    const insEl = createWordElement(this.documentDom, 'w:ins');
    const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    insEl.setAttributeNS(ns, 'w:id', changeId);
    insEl.setAttributeNS(ns, 'w:author', author);
    insEl.setAttributeNS(ns, 'w:date', stamp);

    const rEl = createWordElement(this.documentDom, 'w:r');
    appendRunText(rEl, text);
    insEl.appendChild(rEl);

    if (target.tagName === 'w:p') {
      target.appendChild(insEl);
    } else if (target.parentNode) {
      target.parentNode.insertBefore(insEl, target.nextSibling);
    } else {
      target.appendChild(insEl);
    }
    this._bumpNodePagesRevision();
  }

  public deleteTrackedChange(targetNodeId: string, author: string = 'ASTra', date?: string, reproducible?: boolean, idFactory?: () => number): void {
    const target = this.nodeMap.get(targetNodeId);
    if (!target) {
      throw new Error(`Node with ID "${targetNodeId}" not found in document.`);
    }
    if (target.tagName !== 'w:p') {
      throw toError('E_VALIDATION', `Node "${targetNodeId}" is not a paragraph.`, 'delete it with the delete action and trackChanges');
    }

    // The runs are marked where they are, so rejecting the change brings back their formatting, tabs and breaks.
    writeParagraphText(target, '', {
      tracked: true,
      fields: 'delete',
      author,
      date: date ?? deterministicRevisionIso(reproducible),
      nextId: () => Number(this.nextTrackedChangeId(idFactory)),
    });
    this._bumpNodePagesRevision();
  }

  /**
   * A new document from a built-in template. `TEMPLATE_NAMES` lists the names. `page` sets the paper, orientation and margins:
   * `{ size: 'A4' }`, `{ size: '148x210mm', margins: '20mm' }`, `{ size: 'Letter', orientation: 'landscape' }`. Without it the page is Letter.
   * The template is built for that page, so its tables and tab stops fit it. An unknown name, a page that cannot be laid out, or the old
   * `pageSize` option is an `E_VALIDATION` error that says what to use. `newDocumentWarnings` on the result lists a poor fit.
   * `guide` gives the look: the fonts and the widow control that the guide sets, and its margin (the `page.margins` you give wins).
   *
   * @public
   */
  public static createNewDocument(templateType: string = 'blank', options?: { page?: NewPageOptions; guide?: StyleGuideConfig }): DocxParser {
    const name = (templateType || 'blank').toLowerCase().trim() || 'blank';
    if (!(TEMPLATE_NAMES as readonly string[]).includes(name)) {
      const near = closestNames(name, TEMPLATE_NAMES)[0];
      throw new Error(`E_VALIDATION: unknown template '${templateType}'${near ? ` (did you mean '${near}'?)` : ''}. Remedy: use one of ${TEMPLATE_NAMES.join(', ')}, or the path of a Word file (.docx, .dotx, .docm or .dotm) as the template.`);
    }
    const given = options as Record<string, unknown> | undefined;
    if (given && Object.keys(given).some((k) => k !== 'page' && k !== 'guide')) {
      const old = Object.keys(given).filter((k) => k !== 'page' && k !== 'guide');
      throw new Error(
        `E_VALIDATION: unknown option ${old.map((k) => `'${k}'`).join(', ')}.${old.includes('pageSize') ? " 'pageSize' was replaced by page.size." : ''} Remedy: pass { page: { size, orientation, margins } }, for example { page: { size: 'A4' } }.`
      );
    }
    const guide = given?.guide as StyleGuideConfig | undefined;
    const { page, look, warnings } = templatePageAndLook(name, given?.page as NewPageOptions | undefined, guide);
    const buf = buildTemplate(name, page, look);
    // The template carries the build date and no author. A new document is stamped with the time it is made (or the pinned
    // reproducible time) and, only when ASTRA_AUTHOR is set, that author.
    const zip = new AdmZip(buf);
    const pinned = resolveReproducibleMode(undefined);
    const at = pinned ? resolveDeterministicZipDate() : new Date();
    const core = newDocumentParts({
      title: '',
      author: process.env[AUTHOR_ENV]?.trim() ? resolveDefaultAuthor() : '',
      at,
    })['docProps/core.xml'];
    zip.updateFile('docProps/core.xml', Buffer.from(core, 'utf8'));
    warnings.push(...applyGuideHeaderFooter(zip, guide, { title: '', date: at }));
    if (pinned) clampZipEntryTimes(zip, resolveDeterministicZipDate());
    const parser = new DocxParser(zip.toBuffer());
    // A new document is ASTra's own writing, so its first save normalises every part.
    parser.storedParts.clear();
    parser.getStructuralSummary();
    parser.newDocumentWarnings = warnings;
    return parser;
  }

  /**
   * Makes a new document from a Word file used as a template (`.docx`, `.dotx`, `.docm`, `.dotm`). The file is only read: the document keeps its styles,
   * margins, headers, footers and colours except where `guide` sets them, is retyped as a document (a template is a template by its content type), and is stamped with the time it is
   * made and with `author` (else `ASTRA_AUTHOR`, else the author of the file is kept). A file that holds macros is refused unless `allowMacros` (kept, and the
   * result has to be saved as `.docm`) or `stripMacros` (removed, and the result is a plain document) is set.
   *
   * @public
   */
  public static createFromTemplateFile(
    template: Buffer,
    options?: { allowMacros?: boolean; stripMacros?: boolean; author?: string; page?: NewPageOptions; guide?: StyleGuideConfig }
  ): DocxParser {
    const macro: DocxParserMacroOptions = {
      ...(options?.allowMacros === true ? { allowMacros: true as const } : {}),
      ...(options?.stripMacros === true ? { stripMacros: true as const } : {}),
    };
    // The file is read and checked like any file that is opened: a package that is not a Word document, a zip bomb and macros without a choice are refused here.
    const opened = new DocxParser(template, macro);
    const kept = opened.getMacroParts().filter((part) => !part.endsWith('.rels')).length > 0;
    const zip = new AdmZip(opened.rezip());
    const types = zip.readAsText('[Content_Types].xml');
    zip.updateFile('[Content_Types].xml', Buffer.from(retypeMainPartAsDocument(types, kept), 'utf8'));
    const pinned = resolveReproducibleMode(undefined);
    const author = options?.author?.trim() || (process.env[AUTHOR_ENV]?.trim() ? resolveDefaultAuthor() : undefined);
    const core = zip.getEntry('docProps/core.xml') ? zip.readAsText('docProps/core.xml') : null;
    const stamped = restampCoreProperties(core, pinned ? resolveDeterministicZipDate() : new Date(), author);
    const custom = zip.getEntry('docProps/custom.xml');
    if (custom) zip.updateFile('docProps/custom.xml', Buffer.from(withoutBuiltInTemplateMarker(zip.readAsText('docProps/custom.xml')), 'utf8'));
    if (core === null) zip.addFile('docProps/core.xml', Buffer.from(stamped, 'utf8'));
    else zip.updateFile('docProps/core.xml', Buffer.from(stamped, 'utf8'));
    // The guide wins for every key that it sets: header and footer here, the page and the styles below.
    const guide = options?.guide;
    const at = pinned ? resolveDeterministicZipDate() : new Date();
    const guideNotes = guide ? applyGuideHeaderFooter(zip, guide, { title: /<dc:title>([^<]*)<\/dc:title>/.exec(stamped)?.[1] ?? '', date: at }) : [];
    if (pinned) clampZipEntryTimes(zip, resolveDeterministicZipDate());
    const reopen = kept ? { allowMacros: true as const } : undefined;
    let parser = new DocxParser(zip.toBuffer(), reopen);
    // The page options that the caller gave are applied to every section, and the result says so. The caller's page wins over the guide's.
    const guidePage = {
      ...(options?.page?.size === undefined && guide?.layout.pageSize !== undefined ? { size: guide.layout.pageSize } : {}),
      ...(options?.page?.margins === undefined && pageMarginsOf(guide) !== undefined ? { margins: pageMarginsOf(guide) } : {}),
    };
    const askedPage = options?.page === undefined && Object.keys(guidePage).length === 0 ? undefined : { ...options?.page, ...guidePage };
    const pageNote = applyPageToAllSections(parser.getDocumentDom(), askedPage);
    if (pageNote) parser = new DocxParser(parser.rezip(), reopen);
    const styled = guide ? applyGuideToTemplateStyles(parser.getStylesDom(), guide) : { changed: [], notes: [] };
    const changed = [
      ...styled.changed,
      ...(Object.keys(guidePage).length > 0 ? ['page'] : []),
      ...(guide?.header !== undefined ? ['header'] : []),
      ...(guide?.footer !== undefined ? ['footer'] : []),
    ];
    parser.getStructuralSummary();
    parser.newDocumentWarnings = [
      TEMPLATE_CUSTOM_NOTE,
      // The note speaks of the page the caller gave; a page that only the guide gave is named with the parts the guide changed.
      ...(pageNote && options?.page !== undefined ? [pageNote.note] : []),
      ...(guide ? [changed.length > 0 ? `The style guide changed these parts of the template: ${changed.join(', ')}. Everything else stays as the file has it.` : 'The style guide sets nothing that changes the look of the template.'] : []),
      ...styled.notes,
      ...guideNotes,
    ];
    return parser;
  }

  public static createEmptyDocument(templateType: string = 'blank', options?: { page?: NewPageOptions }): DocxParser {
    return DocxParser.createNewDocument(templateType, options);
  }
}
