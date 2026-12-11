import { z } from 'zod';
import { serverOfficeVersion } from '../lib/mcp/validation-target';
import * as fsp from 'fs/promises';
import * as path from 'path';
import { DocxParser, TEMPLATE_NAMES, getEngineErrorCode, type EngineErrorCode, type NewPageOptions, type ResolvedStyleGuide } from '@attentionform/astra-engine';
import { newPageField, assertWriteTargetNoSymlink, summarizeStyleGuide, writeFileNoFollow, type StyleGuideSummary } from '@attentionform/astra-engine/internal';
import {
  buildClientSessionIdRejection,
  validateSaveTarget,
  type McpSessionStore,
} from '../lib/session-store';
import { attachSessionStyleGuide, resolveMcpStyleGuide } from './compose-document';

/** Templates mirrored from the CLI `create` command: the engine's built-in set. */
export const NEW_DOCUMENT_TEMPLATES = TEMPLATE_NAMES;
export type NewDocumentTemplate = (typeof NEW_DOCUMENT_TEMPLATES)[number];

export const NewDocumentSchema = z
  .object({
    // Without outPath the document is made in memory: no file is written, and save_document needs an outPath.
    outPath: z.string().min(1).max(1024).optional(),
    template: z.enum(NEW_DOCUMENT_TEMPLATES).optional(),
    // Paper, orientation and margins of the new document (default Letter portrait).
    page: newPageField.optional(),
    force: z.boolean().optional(),
    // Style guide attach-at-creation (bundled name or guide file path).
    // Persists for the session; batches inherit it unless they override.
    // Empty is rejected in the handler with a detach hint — no min(1) here
    // on purpose so the hint (not a bare schema error) reaches the caller.
    styleGuide: z.string().max(1024).optional(),
    // Default author for tracked changes and comments that do not name one (falls back to
    // ASTRA_AUTHOR on the server, then "ASTra"). An operation's own author always wins.
    author: z.string().trim().min(1).max(128).optional(),
    sessionId: z
      .string()
      .min(1)
      .max(128)
      .optional()
      .describe(
        'Do not send: session ids are server-minted (sess_<uuid>); a client-supplied value is refused (E_VALIDATION).'
      ),
  })
  .strict();

export type NewDocumentInput = z.infer<typeof NewDocumentSchema>;

export const NEW_DOCUMENT_DESCRIPTION =
  `Create a new .docx from a template (${NEW_DOCUMENT_TEMPLATES.join('|')}; default blank, an empty page) at outPath inside an allowed folder, or in memory when outPath is left out (nothing is written until save_document with an outPath) ` +
  '(a template is a starting document with styles, page setup, header and footer and bracketed placeholders such as [Client name]; every part can be edited afterwards). ' +
  'Optional page {size,orientation,margins} as in pageSetup (size: name or "148x210mm", 1 in to 22 in a side); the template is built for it. pageSize was replaced by page.size. ' +
  '(the folders named with --allowed-dir or ASTRA_EXTRA_DOC_ROOTS; only when none are named, ./documents and the system temp folder). Validates the fresh package before writing ' +
  '(E_VALIDATION when invalid, never writes corruption); refuses to overwrite without {force:true} (E_CONFLICT). ' +
  'Success returns {ok:true,path,sessionId,revision,template,bytes} (no path for an in-memory document) with the file opened into a session ' +
  '(use sessionId for inspect/execute_batch/save). Example {"outPath":"documents/new-report.docx","template":"report"}. ' +
  'Session ids are server-minted (sess_<uuid>, DEPRECATED to supply sessionId: client-supplied values are ' +
  'rejected with E_VALIDATION; deterministic ids are test-only via --allow-client-session-ids). ' +
  'IDs are session-scoped: valid only in the issuing session, must not be stored across sessions. ' +
  'Optional styleGuide (bundled guide name or guide .md path, jailed to the document folder; remote URLs fail closed) ' +
  'attaches a house style to the session at creation: later batches inherit its table/chart/callout defaults, ' +
  'inspect_document shows its compact summary, save_document reports advisory styleWarnings. ' +
  'Guides cannot be detached afterwards: open a new session to work without a guide. ' +
  'Unknown names fail with E_VALIDATION naming the available set.';

type NewDocumentOk = {
  ok: true;
  /** Absent for a document made in memory (no outPath). */
  path?: string;
  sessionId: string;
  revision: number;
  template: NewDocumentTemplate;
  bytes: number;
  /** Compact summary of the guide attached at creation (absent when none). */
  styleGuide?: StyleGuideSummary;
  /** Parser diagnostics of the attached guide (present only when attached). */
  styleGuideWarnings?: string[];
  /** A page that is valid but a poor fit for the template (present only then). */
  warnings?: string[];
};

type NewDocumentErr = {
  ok: false;
  code: EngineErrorCode;
  message: string;
  remedy: string;
};

function newDocError(
  code: NewDocumentErr['code'],
  message: string,
  remedy: string
): NewDocumentErr {
  return { ok: false, code, message, remedy };
}

/**
 * Q0b-gap: resolve the engine code verbatim via the shared table; fallback
 * applies only when the error carries no known code (previously E_LIMIT/
 * E_SECURITY/E_DEPENDENCY/E_AUTH and any other non-listed code collapsed to
 * the per-site fallback). Exported for the E-code contract test.
 */
export function resolveNewDocumentCode(err: unknown, fallback: EngineErrorCode): EngineErrorCode {
  return getEngineErrorCode(err) ?? fallback;
}

/**
 * Create a template document on disk and open it into the session store.
 * Mirrors CLI `create` semantics (template gate + validate-before-write);
 * the write target is jailed to the MCP allowed roots (same jail as save).
 * Never throws — every failure maps to {ok:false,code,remedy}.
 */
export async function handleNewDocument(
  store: McpSessionStore,
  rawArgs: unknown
): Promise<NewDocumentOk | NewDocumentErr> {
  if (rawArgs !== null && typeof rawArgs === 'object' && 'pageSize' in rawArgs) {
    return newDocError('E_VALIDATION', "new_document: 'pageSize' was replaced by page.size", 'Retry with {"page":{"size":"A4"}} (size is a paper name or a size such as "148x210mm"; orientation and margins are also in page).');
  }
  const parsed = NewDocumentSchema.safeParse(rawArgs);
  if (!parsed.success) {
    const detail = parsed.error.issues.map((i) => `${i.path.join('.') || '(root)'}: ${i.message}`).join('; ');
    return newDocError(
      'E_VALIDATION',
      `new_document: invalid input. ${detail}`,
      `Retry with {"template":"report"} or {"outPath":"<allowed-dir>/file.docx","template":"report"} (both optional, default blank; one of ${NEW_DOCUMENT_TEMPLATES.join('|')}).`
    );
  }
  const template: NewDocumentTemplate = parsed.data.template ?? 'blank';
  const force = parsed.data.force ?? false;

  // Fail before writing: a squatted sessionId would otherwise write the file
  // and then surface as E_SESSION from the open below.
  if (
    typeof parsed.data.sessionId === 'string' &&
    parsed.data.sessionId.trim() &&
    !store.getAllowClientSessionIds()
  ) {
    const rej = buildClientSessionIdRejection('new_document', parsed.data.sessionId);
    return newDocError(rej.code, rej.message, rej.remedy);
  }

  let target: string | undefined;
  try {
    target = parsed.data.outPath === undefined ? undefined : validateSaveTarget(parsed.data.outPath);
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    return newDocError(
      resolveNewDocumentCode(err, 'E_SANDBOX'),
      msg,
      (err as { remedy?: string })?.remedy || 'Choose a .docx path inside an allowed directory.'
    );
  }

  // Guide attach resolves before any write: unknown names, jail escapes,
  // and remote URLs fail closed here (E_VALIDATION/E_SANDBOX + remedy) and
  // write nothing. File refs jail to the new document's own folder.
  let guideRef: string | undefined;
  let resolvedGuide: ResolvedStyleGuide | undefined;
  if (parsed.data.styleGuide !== undefined) {
    guideRef = parsed.data.styleGuide;
    if (guideRef.trim() === '') {
      return newDocError(
        'E_VALIDATION',
        'new_document: styleGuide is empty: guides cannot be detached — open a new session to work without a guide.',
        'Omit styleGuide to create a guide-free session, or pass a bundled guide name or guide file path.'
      );
    }
    try {
      resolvedGuide = resolveMcpStyleGuide(guideRef, target !== undefined ? { sessionFilePath: target } : undefined);
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : String(err);
      return newDocError(
        resolveNewDocumentCode(err, 'E_VALIDATION'),
        msg,
        (err as { remedy?: string })?.remedy || 'Pass a bundled guide name or a guide file path inside the allowed directory.'
      );
    }
  }

  if (!force && target !== undefined) {
    try {
      await fsp.access(target);
      return newDocError(
        'E_CONFLICT',
        `new_document: destination "${path.basename(target)}" already exists (refusing to overwrite without force)`,
        'Retry with {"force":true} to overwrite, or choose a different outPath.'
      );
    } catch {
      /* destination is free — proceed */
    }
  }

  let parser: DocxParser;
  try {
    parser = DocxParser.createNewDocument(template, parsed.data.page !== undefined ? { page: parsed.data.page as NewPageOptions } : undefined);
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    return newDocError(
      resolveNewDocumentCode(err, 'E_IO'),
      `new_document: template build failed: ${msg}`,
      (err as { remedy?: string })?.remedy || 'Retry with template blank and report the template name.'
    );
  }

  try {
    const validation = await parser.validateOOXML({ officeVersion: serverOfficeVersion() });
    if (!validation.ok) {
      const first = (validation.errors?.[0] ?? {}) as { description?: unknown; message?: unknown; xPath?: unknown; path?: unknown };
      const desc =
        (typeof first.description === 'string' && first.description) ||
        (typeof first.message === 'string' && first.message) ||
        'OOXML validation failed';
      const xp = typeof first.xPath === 'string' ? first.xPath : typeof first.path === 'string' ? first.path : undefined;
      const at = typeof xp === 'string' ? ` at ${xp}` : '';
      return newDocError(
        'E_VALIDATION',
        `new_document: fresh "${template}" template failed validation${at}: ${String(desc).slice(0, 500)}`,
        'Retry with template blank and report the template name.'
      );
    }
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    return newDocError(
      resolveNewDocumentCode(err, 'E_VALIDATION'),
      `new_document: validation failed: ${msg.slice(0, 500)}`,
      (err as { remedy?: string })?.remedy || 'Retry with template blank and report the template name.'
    );
  }

  let buf: Buffer;
  try {
    buf = parser.rezip();
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    return newDocError(
      resolveNewDocumentCode(err, 'E_IO'),
      `new_document: cannot serialize document: ${msg}`,
      (err as { remedy?: string })?.remedy || 'Retry new_document; re-open if the store is at capacity.'
    );
  }

  try {
    // A full store refuses before the file is written, so that a refusal leaves no file behind.
    store.assertRoomFor(buf.length, 'new_document');
  } catch (err: unknown) {
    return newDocError('E_QUOTA', err instanceof Error ? err.message : String(err), (err as { remedy?: string }).remedy ?? 'Close a document with close_document, then retry new_document.');
  }

  try {
    if (target !== undefined) {
      // M1: dangling-symlink leaf refused before mkdir/write (same guard as
      // save_document: lstat the full component chain + O_NOFOLLOW write).
      assertWriteTargetNoSymlink(target);
      await fsp.mkdir(path.dirname(target), { recursive: true });
      assertWriteTargetNoSymlink(target);
      await writeFileNoFollow(target, buf);
    }
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    return newDocError(
      resolveNewDocumentCode(err, 'E_IO'),
      `new_document: write failed for "${target}": ${msg}`,
      (err as { remedy?: string })?.remedy || 'Check the outPath directory is writable and retry new_document.'
    );
  }

  try {
    const handle = target !== undefined ? await store.openDocument(target, parsed.data.sessionId, undefined, false) : await store.openBuffer(buf, 'new-document.docx', parsed.data.sessionId);
    if (parsed.data.author !== undefined) handle.ast.settings.defaultAuthor = parsed.data.author;
    let bytes = buf.length;
    try {
      if (target !== undefined) bytes = (await fsp.stat(target)).size;
    } catch {
      /* keep in-memory size */
    }
    if (guideRef !== undefined && resolvedGuide !== undefined) {
      attachSessionStyleGuide(handle, guideRef, resolvedGuide);
    }
    return {
      ok: true,
      ...(target !== undefined ? { path: target } : {}),
      sessionId: handle.sessionId,
      revision: handle.revision,
      template,
      bytes,
      ...(parser.newDocumentWarnings.length > 0 ? { warnings: [...parser.newDocumentWarnings] } : {}),
      ...(resolvedGuide !== undefined
        ? {
            styleGuide: summarizeStyleGuide(resolvedGuide.config),
            styleGuideWarnings: [...resolvedGuide.warnings],
          }
        : {}),
    };
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    const code = resolveNewDocumentCode(err, 'E_SESSION');
    return newDocError(
      code,
      `new_document: ${target !== undefined ? 'file written but ' : ''}session open failed (${code}): ${msg.slice(0, 500)}`,
      (err as { remedy?: string })?.remedy || (target !== undefined ? 'Call open_document with the returned path to establish a session.' : 'Retry new_document.')
    );
  }
}
