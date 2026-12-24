import { createHash } from 'crypto';
// MS-Q2b PART1_QUALITY Q2.2: verbatim split from lib/mcp-tool-adapter.ts (lines 1926-2196 + 2203-2273).
// Zero logic edits (pathDirname + restore helpers live in ../diff and are imported).
import { chosenAuthor } from '../../../../git';
import { serverOfficeVersion } from '../validation-target';
import * as fsp from 'fs/promises';
import * as path from 'path';
import { assertFileUnchanged, isSameFile, getOriginalInfo, getEngineErrorCode, lintDocumentStyle, type StyleWarning } from '../../../../internal';
import { BASELINE_MAX_ERRORS, cloneAST, applyDocumentIdentity, holdDocumentIdentity, judgeAgainstBaseline, assertWriteTargetNoSymlink, chartXmlGetterForAst, commitChange, assertHistoryReadyForWrite, commitStateIfDiffersFromHead, refreshAstInPlace, macroChoiceError, revisionsRemedy, writeFileNoFollow, type DocumentIdentityResult } from '../../../../internal';
import type { McpSessionStore } from '../../session-store';
import { collectFileStateForGit, collectTrackedExtrasForGit, ensureGitRepo, keepReplacedVersion, validateSaveTarget, assertSessionFileInReach, sessionFileInReach } from '../../session-store';
import { readParserNormalizations, mergeNormalized } from '../normalize-read';
import {
  mcpError,
  mcpErrorFrom,
  sanitizeCommitMessage,
  sanitizeCommitAuthor,
  COMMIT_MESSAGE_MAX,
  COMMIT_AUTHOR_MAX,
  COMMIT_AUTHOR_DEFAULT,
  invalidInput,
} from '../errors';
import type { McpErrorShape } from '../errors';
import {
  adoptBaseline,
  introducedError,
  resolveBaseline,
  strictValidationDefault,
  summarizeValidationErrors,
  validationField,
  withToleratedNote,
} from '../baseline-gate';
import {
  AUDIT_NODE_IDS_MAX,
  diffChangedValuesAcrossParse,
  collectAstIdTexts,
  parseSavedIdTextsOrdered,
  countPendingRevisionsInParser,
  remedyForValidationError,
  collectTableNodeIdsInOrder,
  formatValidationLocation,
  logRestoreFailure,
  honestRestoreRemedy,
  pathDirname,
} from '../diff';
import type { ChangedValue } from '../diff';
import { SaveDocumentSchema, CloseDocumentSchema } from '../schemas';
import { expandHomePath } from '../../../../sandbox/paths';

/**
 * Validating save — throwing core.
 * M2 contract (consistent, tested):
 * - executeSaveDocument THROWS on every failure (invalid input E_VALIDATION,
 *   unknown/expired session E_SESSION, sandbox escape E_SANDBOX, invalid
 *   package E_VALIDATION, write failure E_IO). All throws carry {code,remedy}.
 * - handleSaveDocument NEVER throws: it wraps this core and maps every throw
 *   to the {ok:false,code,remedy} return contract. Tool transport MUST go
 *   through handleSaveDocument (single source of truth).
 * Never writes corruption: OOXML validation gates the write, and the save
 * target is jailed (M3) before any mkdir/write.
 */
export async function executeSaveDocument(
  store: McpSessionStore,
  input: unknown
): Promise<{
  ok: true;
  sessionId: string;
  path: string;
  revision: number;
  /** Absent for a copy (copy: true): a copy records no history. */
  commitId?: string;
  commitMessage?: string;
  /** True when this wrote a copy and left the session's file, state and history as they were. */
  copy?: true;
  /** Result of the validator gate: clean, or tolerated with the number of errors the file already had. */
  validation:
    | { ok: true; valid: true; errorCount: 0 }
    | { ok: false; valid: false; errorCount: number; tolerated: true; preExistingErrors: number; introducedErrors: 0; messages: string[] };
  /** The title written from the content because dc:title was a template placeholder, and where it came from. */
  title?: string;
  titleSetFrom?: string;
  /** The configured author written as creator in place of the tool default. */
  creatorSet?: string;
  /** R-1: pending tracked revisions (w:ins + w:del) in the saved package. */
  revisionsPending: number;
  /** R-1: accept remedy, present only when revisionsPending > 0. */
  revisionsRemedy?: string;
  /** Advisory old→new value summaries (saved baseline -> live just saved; bounded, see CHANGED_VALUES_MAX). */
  changedValues: ChangedValue[];
  /** True when the count or per-string cap truncated changedValues. */
  changedValuesTruncated: boolean;
  /** Present when no baseline was computable (new target / unreadable bytes). */
  changedValuesReason?: string;
  /** Normalizer rewrites applied by this save (display-only core log). */
  normalized: string[];
  /**
   * Advisory style findings under the session guide (never blocking).
   * Absent when no guide is attached (guide-less saves stay byte-identical).
   */
  styleWarnings?: StyleWarning[];
}> {
  const parsed = SaveDocumentSchema.safeParse(input);
  if (!parsed.success) {
    const detail = parsed.error.issues.map((i) => `${i.path.join('.') || '(root)'}: ${i.message}`).join('; ');
    throw Object.assign(new Error(`save_document: invalid input. ${detail}`), {
      code: 'E_VALIDATION',
      remedy: 'Retry save_document with {sessionId} (optional outPath .docx).',
    });
  }
  // Handler-level cap enforcement (wire schema is unbounded on purpose so
  // over-long input reaches here with a remedy instead of a bare MCP -32602).
  if (typeof parsed.data.message === 'string' && parsed.data.message.length > COMMIT_MESSAGE_MAX) {
    throw Object.assign(
      new Error(
        `save_document: message exceeds ${COMMIT_MESSAGE_MAX} chars (got ${parsed.data.message.length})`
      ),
      {
        code: 'E_VALIDATION',
        remedy: `Shorten message to <=${COMMIT_MESSAGE_MAX} chars (single-line commit subject; newlines become spaces) and retry save_document.`,
      }
    );
  }
  if (typeof parsed.data.author === 'string' && parsed.data.author.length > COMMIT_AUTHOR_MAX) {
    throw Object.assign(
      new Error(`save_document: author exceeds ${COMMIT_AUTHOR_MAX} chars (got ${parsed.data.author.length})`),
      {
        code: 'E_VALIDATION',
        remedy: `Shorten author to <=${COMMIT_AUTHOR_MAX} chars (blank falls back to ${COMMIT_AUTHOR_DEFAULT}) and retry save_document.`,
      }
    );
  }
  if (parsed.data.allowMacros === true && parsed.data.stripMacros === true) throw macroChoiceError();
  const saveMacroOpts =
    parsed.data.allowMacros === true
      ? { allowMacros: true as const }
      : parsed.data.stripMacros === true
        ? { stripMacros: true as const }
        : undefined;
  return store.withSession(parsed.data.sessionId, async (handle) => {
    // Macro disposition override for this save (refuse-default): strip
    // removes macro parts now, allow preserves them byte-identical. Omitted
    // keeps the session disposition; the gates below still refuse by default.
    // Refused here, before anything changes the open document (stripMacros purges parts), and again just before the write.
    const refuseOutsideChange = async (file: string): Promise<void> => {
      if (parsed.data.overwrite === true || parsed.data.copy === true || !path.isAbsolute(handle.filePath) || !sessionFileInReach(handle.filePath) || !(await isSameFile(file, handle.filePath))) return;
      await assertFileUnchanged(file, handle.lastWrittenSha256, 'save_document',
        'Close and open the file again to work on the new content (unsaved edits here are lost), save to another file with outPath, or pass overwrite: true to replace it with this document.');
    };
    // Without outPath the file of the document is written: not the agent's when the host handed it over from elsewhere.
    if (parsed.data.outPath === undefined) assertSessionFileInReach(handle.filePath);
    await refuseOutsideChange(path.resolve(expandHomePath((parsed.data.outPath ?? handle.filePath).trim())));
    if (saveMacroOpts) handle.parser.applyMacroChoice(saveMacroOpts, 'save');
    // M3: jail the save target BEFORE validation/write (covers both the
    // default session path and an explicit outPath, including symlink-parent
    // escapes via nearest-ancestor canonicalization). Throws E_SANDBOX.
    if (parsed.data.outPath === undefined && !path.isAbsolute(handle.filePath)) {
      throw Object.assign(new Error('save_document: this document is in memory and has no file yet'), {
        code: 'E_VALIDATION',
        remedy: 'Pass outPath: a .docx path inside an allowed folder.',
      });
    }
    const rawTarget = parsed.data.outPath ?? handle.filePath;
    const target = validateSaveTarget(rawTarget);
    const copy = parsed.data.copy === true;
    const ownFile = path.isAbsolute(handle.filePath) && (await isSameFile(target, handle.filePath));
    if (copy && (parsed.data.outPath === undefined || ownFile)) {
      throw Object.assign(new Error('E_VALIDATION: save_document: copy writes a copy, so it needs an outPath other than the document\'s own file'), {
        code: 'E_VALIDATION',
        remedy: 'Give outPath a new .docx path with copy: true, or leave copy out to save the document itself.',
      });
    }
    const macroParts = handle.parser.getMacroParts();
    const isStripped = parsed.data.stripMacros === true || handle.parser.getDroppedMacroEntries().length > 0;
    if (macroParts.length > 0 && !/\.(docm|dotm)$/i.test(target)) {
      const shown = macroParts.slice(0, 3).join(', ') + (macroParts.length > 3 ? `, +${macroParts.length - 3} more` : '');
      throw Object.assign(
        new Error(
          `E_VALIDATION: save_document: the output keeps macro parts (${shown}) so it must be named .docm or .dotm; Word does not open a .docx that holds them`
        ),
        {
          code: 'E_VALIDATION',
          remedy: `name the output "${path.basename(target)}" with a .docm extension, or add stripMacros: true to remove the macro parts`,
        }
      );
    }
    if (isStripped && macroParts.length === 0 && /\.(docm|dotm)$/i.test(target)) {
      throw Object.assign(
        new Error(
          `E_VALIDATION: save_document: stripMacros removes the macro parts, so the result is a plain document and cannot be written to "${path.basename(target)}", a macro-enabled name`
        ),
        {
          code: 'E_VALIDATION',
          remedy: `write the result to a .docx with outPath: "${path.basename(target).replace(/\.docm$/i, '.docx')}", or use allowMacros: true to keep the macro parts in the .docm`,
        }
      );
    }
    const strict = parsed.data.strict ?? strictValidationDefault();
    // Paragraphs that share a w14:paraId are renumbered by the validation below (and logged); strict keeps the refusal.
    // The history then records the target file as it is on disk before this save, so one revert returns it.
    const paraIdPolicy = strict ? 'refuse' : 'renumber';
    const renumbers = paraIdPolicy === 'renumber' && handle.parser.getDuplicateParaIds().length > 0;
    const dupPreState = renumbers ? collectFileStateForGit(target) : null;
    // A saved document never carries a template placeholder as its title (for example "Report"): when
    // dc:title still is one, it is written from the cover, the Title or the first Heading 1. The save
    // result names what was done (titleSetFrom), so the change is never hidden.
    let identity: DocumentIdentityResult = {};
    const putIdentityBack = holdDocumentIdentity(handle.ast, handle.parser);
    try {
      identity = applyDocumentIdentity(handle.ast, handle.parser);
    } catch {
      /* the properties are advisory; a failure here must not block the save */
    }
    // Building renumbers repeated ids in the open document. The same way back as after a failed batch: restore the
    // package, then re-read the blocks under the ids they had.
    const beforeRenumbering = renumbers ? { pkg: handle.parser.capturePackageSnapshot(), ast: cloneAST(handle.ast) } : null;
    // The open document keeps what the build changed (those ids, the title and creator) only when its own file was
    // written. Every other way out puts it back: a refusal, a failed write or history commit, a copy.
    let settled = false;
    const putBack = () => {
      if (settled) return;
      settled = true;
      if (beforeRenumbering) {
        handle.parser.restorePackageSnapshot(beforeRenumbering.pkg);
        refreshAstInPlace(handle.ast, handle.parser, { carryIdentityFrom: beforeRenumbering.ast });
      }
      putIdentityBack();
    };
    try {
      // One build for the request: the validator checks the bytes that are written.
      const { bytes: checkedBytes, validation } = await handle.parser.buildChecked({
        maxErrors: BASELINE_MAX_ERRORS,
        duplicateParaIds: paraIdPolicy,
        officeVersion: serverOfficeVersion(),
      });
      // The repairs of that build, read before anything else can build again.
      const saveNormalized = mergeNormalized(readParserNormalizations(handle.parser));
      // A file that already had validator errors may be saved when this edit adds none (not in strict
      // mode). Anything that cannot be compared is refused exactly as before.
      const verdict = validation.ok
        ? ({ kind: 'clean' } as const)
        : strict
          ? ({ kind: 'incomparable', reason: 'no-baseline' } as const)
          : judgeAgainstBaseline(validation, await resolveBaseline(handle));
      // Put back before the refusal is worded, so that it names blocks as the session lists them.
      if (verdict.kind !== 'clean' && verdict.kind !== 'tolerated') putBack();
      if (verdict.kind === 'introduced') throw introducedError('save_document', verdict);
      if (verdict.kind !== 'clean' && verdict.kind !== 'tolerated') {
        const first = validation.errors[0] as unknown as
          | { description?: unknown; message?: unknown; xPath?: unknown; path?: unknown }
          | undefined;
        const desc =
          (typeof first?.description === 'string' && first.description) ||
          (typeof first?.message === 'string' && first.message) ||
          'OOXML validation failed';
        const xp = typeof first?.xPath === 'string' ? first.xPath : (typeof first?.path === 'string' ? first.path : undefined);
        const at = formatValidationLocation(xp, collectTableNodeIdsInOrder(handle.ast));
        const count = Array.isArray(validation.errors) && validation.errors.length > 1 ? ` (${validation.errors.length} errors, showing first)` : '';
        throw Object.assign(new Error(`E_VALIDATION: save blocked: package invalid${at}${count}: ${String(desc).slice(0, 2000)}`), {
          code: 'E_VALIDATION',
          // Phase C-1c: xpath-specific remedy (docPr/@id, tbl children,
          // relationships each name their own fix).
          remedy:
            remedyForValidationError(xp, desc) +
            (count ? ' validate_document lists every error with its location.' : ''),
          errorCount: validation.errors.length,
          errors: summarizeValidationErrors(validation.errors),
        });
      }
      // Refuse before the target or its history is touched when an initialization lock is held or an interrupted
      // initialization left no history, instead of writing and rolling back after the commit fails.
      // Again after the build, which takes time: writing over the document's own file must not lose a change made meanwhile.
      await refuseOutsideChange(target);
      if (!copy) await assertHistoryReadyForWrite(target);
      if (parsed.data.overwrite === true && ownFile && !copy) await keepReplacedVersion(target, 'save_document');
      if (dupPreState && !copy) {
        try {
          await ensureGitRepo(target, dupPreState.xml, dupPreState.extras, undefined, chosenAuthor(handle.ast.settings.defaultAuthor));
          await commitStateIfDiffersFromHead(target, dupPreState.xml, 'save_document: the file before a save that renumbered its repeated paragraph ids', dupPreState.extras, chosenAuthor(handle.ast.settings.defaultAuthor));
        } catch {
          /* history is best effort here; the save below records its own commit */
        }
      }
      if (renumbers && !copy && handle.parser.lastParaIdRenumbering.length > 0) await refreshAstInPlace(handle.ast, handle.parser);
      // A tolerated guard refusal has no bytes, and this build raises it.
      const buf = checkedBytes ?? handle.parser.rezip();
      if (copy) {
        // Save a Copy: the bytes go to the target; the session's file, revision markers, baseline and history stay.
        try {
          assertWriteTargetNoSymlink(target);
          await fsp.mkdir(pathDirname(target), { recursive: true });
          assertWriteTargetNoSymlink(target);
          await writeFileNoFollow(target, buf);
        } catch (err: unknown) {
          if (getEngineErrorCode(err) === 'E_SANDBOX' || (err as { code?: string })?.code === 'E_SANDBOX') throw err;
          const msg = err instanceof Error ? err.message : String(err);
          throw Object.assign(new Error(`save_document: write failed for the copy: ${msg}`), {
            code: 'E_IO',
            remedy: 'Check the outPath directory is writable and retry save_document.',
          });
        }
        const pending = countPendingRevisionsInParser(handle.parser);
        const pendingRemedy = revisionsRemedy(pending);
        return {
          ok: true as const,
          sessionId: handle.sessionId,
          path: target,
          copy: true as const,
          revision: handle.revision,
          revisionsPending: pending,
          validation: validationField(validation, verdict),
          ...(pendingRemedy ? { revisionsRemedy: pendingRemedy } : {}),
          changedValues: [],
          changedValuesTruncated: false,
          changedValuesReason: 'A copy is not compared with an earlier save.',
          normalized: saveNormalized,
          ...(identity.titleSetFrom ? { title: identity.title, titleSetFrom: identity.titleSetFrom } : {}),
          ...(identity.creatorSet ? { creatorSet: identity.creatorSet } : {}),
        };
      }
      // What the history will record, taken BEFORE the target is touched: when the package parts cannot be collected,
      // the save fails with the file, the history and the session exactly as they were. The parser does not change
      // between here and the commit, so this is the saved package.
      const savedXml = handle.parser.readDocumentXml();
      const extras = collectTrackedExtrasForGit(handle.parser);
      // Commit-failure atomicity: snapshot the on-disk bytes plus the revision
      // markers BEFORE the write lands, so a later commit throw can put
      // everything back and advance nothing.
      const prevRevision = handle.revision;
      const prevSavedRevision = handle.savedRevision;
      const prevByteSize = handle.byteSize;
      const prevFilePath = handle.filePath;
      let prevBytes: Buffer | null = null;
      try {
        prevBytes = await fsp.readFile(target);
      } catch {
        prevBytes = null;
      }
      try {
        // M1: lstat the leaf (refuse symlinks incl. dangling) before mkdir
        // (mkdir -p through a symlink parent would create outside dirs) and
        // again before the O_NOFOLLOW write (race window).
        assertWriteTargetNoSymlink(target);
        await fsp.mkdir(pathDirname(target), { recursive: true });
        assertWriteTargetNoSymlink(target);
        await writeFileNoFollow(target, buf);
      } catch (err: unknown) {
        // M1: symlink refusals (E_SANDBOX) pass through verbatim — never
        // collapsed to E_IO — so the jail verdict stays loud.
        if (getEngineErrorCode(err) === 'E_SANDBOX' || (err as { code?: string })?.code === 'E_SANDBOX') throw err;
        const msg = err instanceof Error ? err.message : String(err);
        // A failed write can leave a torn target behind: best-effort restore
        // of the prior bytes keeps the commit path invariant (no partial file).
        let diskOk = true;
        try {
          if (prevBytes !== null) {
            await writeFileNoFollow(target, prevBytes);
          } else {
            await fsp.unlink(target);
          }
        } catch (restoreErr: unknown) {
          diskOk = false;
          logRestoreFailure('save_document', target, 'disk', restoreErr);
        }
        const remedy = diskOk
          ? 'Check the outPath directory is writable and retry save_document.'
          : honestRestoreRemedy('save_document', true, false, '', `write failed for "${target}": ${msg}`);
        throw Object.assign(new Error(`save_document: write failed for "${target}": ${msg}`), {
          code: 'E_IO',
          remedy,
        });
      }
      // History commit AFTER the file lands: the sidecar repo records the
      // exact saved package (document.xml + tracked extras, collected above). Omitted messages
      // fall back deterministically from the revision delta (k ops since the
      // last save; a clean first save is the initial baseline).
      const opsSinceSave = handle.revision - handle.savedRevision;
      const fallbackMessage =
        opsSinceSave <= 0
          ? `save_document: rev ${handle.revision} (initial baseline)`
          : `save_document: rev ${handle.revision} (${opsSinceSave} ops since last save)`;
      const baseMessage = sanitizeCommitMessage(parsed.data.message, fallbackMessage);
      const commitMessage = verdict.kind === 'tolerated' ? withToleratedNote(baseMessage, verdict.preExisting) : baseMessage;
      const session = chosenAuthor(handle.ast.settings.defaultAuthor);
      const authorName = sanitizeCommitAuthor(parsed.data.author ?? session);
      let commitId: string;
      try {
        await ensureGitRepo(target, savedXml, extras, prevBytes ?? undefined, session);
        commitId = await commitChange(target, savedXml, commitMessage, extras, undefined, authorName);
      } catch (err: unknown) {
        const msg = err instanceof Error ? err.message : String(err);
        // The write already landed but history did not: restore the prior disk
        // bytes and revision markers so no disk-ahead-of-history state remains.
        let diskOk = true;
        try {
          if (prevBytes !== null) {
            await writeFileNoFollow(target, prevBytes);
          } else {
            await fsp.unlink(target);
          }
        } catch (restoreErr: unknown) {
          diskOk = false;
          logRestoreFailure('save_document', target, 'disk', restoreErr);
        }
        handle.revision = prevRevision;
        handle.savedRevision = prevSavedRevision;
        handle.byteSize = prevByteSize;
        handle.filePath = prevFilePath;
        const okRemedy = 'The .docx file was left unchanged. Retry save_document to record history.';
        // S3c: engine codes pass through verbatim (E_QUOTA from history quotas
        // stays loud); uncoded failures stay E_IO. Sibling pattern:
        // getEngineErrorCode (visual/export/compose). Prefer the engine's own
        // remedy when present so quota guidance survives the envelope.
        const preserved = getEngineErrorCode(err);
        const engineRemedy =
          typeof (err as { remedy?: unknown }).remedy === 'string'
            ? String((err as { remedy?: unknown }).remedy)
            : undefined;
        const baseRemedy = engineRemedy ?? okRemedy;
        throw Object.assign(new Error(`save_document: history commit failed, file restored: ${msg}`), {
          code: preserved ?? 'E_IO',
          remedy: diskOk
            ? baseRemedy
            : honestRestoreRemedy('save_document', true, diskOk, baseRemedy, `history commit failed: ${msg}`),
        });
      }
      // The file and its history hold the saved document, so the open one stays as written.
      settled = true;
      // Before anything that can throw: the file holds these bytes now, so the next save must not take them for someone else's.
      handle.lastWrittenSha256 = createHash('sha256').update(buf).digest('hex');
      try {
        handle.filePath = target;
        if (prevFilePath !== target || !handle.originalInfo) {
          handle.originalInfo = await getOriginalInfo(target);
          handle.originalPin = handle.originalInfo.available ? { kind: 'retained', sha256: handle.originalInfo.sha256 } : undefined;
        }
        if (prevFilePath !== target) handle.originalWarning = undefined;
        if (!handle.originalInfo.available && !['no-history', 'predates-feature', 'not-applicable'].includes(handle.originalInfo.reason)) {
          handle.originalWarning = `Exact-original recovery is unavailable: ${handle.originalInfo.reason}. Keep a separate copy of the input file.`;
        }
        handle.byteSize = buf.length;
        // Audit bridge: snapshot the since-save footprint BEFORE markSaved
        // resets the accumulator, then annotate the new head commit.
        const auditNodeIds = [...handle.pendingAudit.nodeIds];
        const auditOps = handle.pendingAudit.ops;
        // Successful save re-syncs the saved marker (clears dirty).
        store.markSaved(handle);
        // The saved state is the new baseline: later saves are compared with what was just written.
        adoptBaseline(handle, validation);
        store.recordCommitMeta(commitId, {
          author: authorName,
          timestampMs: Date.now(),
          opCount: Math.max(auditOps, opsSinceSave),
          affectedNodeIds: auditNodeIds.slice(0, AUDIT_NODE_IDS_MAX),
        });
      } catch {
        // Bookkeeping must never fail a validated save.
      }
      // R-1: surface pending tracked revisions on the saved package so
      // consumers stop shipping redline PDFs unknowingly. Advisory only —
      // the save still succeeds, nothing is auto-accepted.
      const saveRevisionsPending = countPendingRevisionsInParser(handle.parser);
      const saveRevisionsRemedy = revisionsRemedy(saveRevisionsPending);
      // Advisory value diff: saved baseline (pre-write bytes) -> live just
      // saved. Bounded + best-effort; never fails the save. prevBytes null
      // (new outPath target) or unparsable bytes yield empty + reason.
      const liveIdTexts = collectAstIdTexts(handle.ast);
      let changedValues: ChangedValue[] = [];
      let changedValuesTruncated = false;
      let changedValuesReason: string | undefined;
      try {
        const savedBefore = await parseSavedIdTextsOrdered(prevBytes);
        if (!savedBefore) {
          changedValuesReason = prevBytes
            ? 'Saved baseline unreadable; value diff not computable.'
            : 'No prior saved bytes at target; value diff has no baseline.';
        } else {
          // Across-parse diff: the reparse mints positional ids, so match
          // shared ids by id and zip orphans positionally (silent on equal).
          const diff = diffChangedValuesAcrossParse(liveIdTexts, savedBefore, true);
          changedValues = diff.values;
          changedValuesTruncated = diff.truncated;
        }
      } catch {
        changedValues = [];
        changedValuesTruncated = false;
        changedValuesReason = 'Value diff failed; treated as not computable.';
      }
      return {
        ok: true as const,
        sessionId: handle.sessionId,
        path: target,
        ...(handle.originalWarning ? { originalWarning: handle.originalWarning } : {}),
        revision: handle.revision,
        commitId,
        commitMessage,
        revisionsPending: saveRevisionsPending,
        validation: validationField(validation, verdict),
        ...(saveRevisionsRemedy ? { revisionsRemedy: saveRevisionsRemedy } : {}),
        changedValues,
        changedValuesTruncated,
        ...(changedValuesReason ? { changedValuesReason } : {}),
        // Display-only: the core save-path hook healed during the rezip above.
        normalized: saveNormalized,
        ...(identity.titleSetFrom ? { title: identity.title, titleSetFrom: identity.titleSetFrom } : {}),
        ...(identity.creatorSet ? { creatorSet: identity.creatorSet } : {}),
        // Advisory style pass under the session guide (read-only, best-effort,
        // never blocks the save). Absent without a guide. The stored chart
        // reader mirrors validate/document-manager so persisted twin colors
        // flag the same as the CLI.
        ...(handle.styleGuide !== undefined
          ? {
              styleWarnings: lintDocumentStyle(
                handle.ast,
                handle.styleGuide,
                chartXmlGetterForAst(handle.ast, (part) => {
                  try {
                    return handle.parser.getZipAdapter().readTextOrNull(part);
                  } catch {
                    return undefined;
                  }
                }),
              ),
            }
          : {}),
      };
    } finally {
      putBack();
    }
  });
}

/**
 * M2: return-contract wrapper — NEVER throws.
 * Maps every executeSaveDocument throw to {ok:false,code,remedy} so tool
 * transport sees a single consistent shape. Tested: invalid input, sandbox
 * escape, unknown session, and validation failure all return (never throw).
 */
export async function handleSaveDocument(
  store: McpSessionStore,
  input: unknown
): Promise<{
  ok: true;
  sessionId: string;
  path: string;
  revision: number;
  commitId?: string;
  commitMessage?: string;
  copy?: true;
  /** Result of the validator gate: clean, or tolerated with the number of errors the file already had. */
  validation:
    | { ok: true; valid: true; errorCount: 0 }
    | { ok: false; valid: false; errorCount: number; tolerated: true; preExistingErrors: number; introducedErrors: 0; messages: string[] };
  /** The title written from the content because dc:title was a template placeholder, and where it came from. */
  title?: string;
  titleSetFrom?: string;
  /** The configured author written as creator in place of the tool default. */
  creatorSet?: string;
  /** R-1: pending tracked revisions (w:ins + w:del) in the saved package. */
  revisionsPending: number;
  /** R-1: accept remedy, present only when revisionsPending > 0. */
  revisionsRemedy?: string;
  /** Advisory old→new value summaries (saved baseline -> live just saved; bounded). */
  changedValues: ChangedValue[];
  /** True when the count or per-string cap truncated changedValues. */
  changedValuesTruncated: boolean;
  /** Present when no baseline was computable. */
  changedValuesReason?: string;
  /** Normalizer rewrites applied by this save (display-only core log). */
  normalized: string[];
  /** Advisory style findings under the session guide (absent without a guide). */
  styleWarnings?: StyleWarning[];
} | McpErrorShape> {
  try {
    return await executeSaveDocument(store, input);
  } catch (err: unknown) {
    return mcpErrorFrom(err, 'E_VALIDATION', 'Fix the flagged content and retry save_document.');
  }
}

export async function handleCloseDocument(
  store: McpSessionStore,
  input: unknown
): Promise<
  | { ok: true; sessionId: string; dirty: boolean; discardedRevisions: number; warning?: string }
  | McpErrorShape
> {
  const parsed = CloseDocumentSchema.safeParse(input);
  if (!parsed.success) {
    const detail = parsed.error.issues.map((i) => `${i.path.join('.') || '(root)'}: ${i.message}`).join('; ');
    return invalidInput(`close_document: invalid input. ${detail}`);
  }
  // H2: closeDocument throws E_CONFLICT when a batch holds the session lock.
  // Map it to the return contract (do not let it escape as a throw).
  try {
    const outcome = await store.closeDocument(parsed.data.sessionId);
    if (!outcome.closed) {
      return mcpError(
        'E_SESSION',
        `close_document: unknown session "${parsed.data.sessionId}"`,
        'The session is already closed or expired; no action needed.'
      );
    }
    // A dirty close warns instead of silently discarding: dirty + the
    // discarded revision count ride on the success envelope.
    return {
      ok: true as const,
      sessionId: parsed.data.sessionId,
      dirty: outcome.wasDirty,
      discardedRevisions: outcome.discardedRevisions,
      ...(outcome.wasDirty
        ? {
            warning:
              `close_document closed a session with ${outcome.discardedRevisions} revision(s) of edits that were not saved to its own file (a save with copy:true keeps them in the copy only). ` +
              'To change the file itself, save via save_document without copy before closing.',
          }
        : {}),
    };
  } catch (err: unknown) {
    return mcpErrorFrom(err, 'E_CONFLICT', 'Wait for the in-flight batch to finish, then retry close_document.');
  }
}
