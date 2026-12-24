import { z } from 'zod';
import { namingReplacements, REPLACED_NEW_DOCUMENT_FIELDS } from '../../removed-fields';
import { serverOfficeVersion } from '../lib/mcp/validation-target';
import * as fsp from 'fs/promises';
import * as path from 'path';
import { DocxParser, TEMPLATE_NAMES, closestNames, isTemplateFileRef, getEngineErrorCode, type EngineErrorCode, type NewPageOptions, type ResolvedStyleGuide } from '../../internal';
import { newPageField, assertWriteTargetNoSymlink, summarizeStyleGuide, writeFileNoFollow, type StyleGuideSummary } from '../../internal';
import {
  buildClientSessionIdRejection,
  validateDocPath,
  validateSaveTarget,
  type McpSessionStore, getMcpAllowedRoots } from '../lib/session-store';
import { attachSessionStyleGuide, resolveMcpStyleGuide } from './compose-document';
import { composeDocument } from '../../compose/markdown';
import { isMarkdownTemplateRef, loadMarkdownTemplate, type LoadedMarkdownTemplate } from '../../compose/markdown-template-file';
import type { ExecutionResult } from '../../operation-engine';
import type { PlaceholderHit } from '../../placeholders';
import { pathsForModel } from '../lib/mcp/errors';

/** Templates mirrored from the CLI `create` command: the engine's built-in set. */
export const NEW_DOCUMENT_TEMPLATES = TEMPLATE_NAMES;
const TEMPLATE_FILE_EXTENSIONS = ['.docx', '.dotx', '.docm', '.dotm'] as const;
export type NewDocumentTemplate = (typeof NEW_DOCUMENT_TEMPLATES)[number];

export const NewDocumentSchema = z
  .object({
    // Without outPath the document is made in memory: no file is written, and save_document needs an outPath.
    outPath: z.string().min(1).max(1024).optional(),
    // A built-in template name, or the path of a Word file (.docx, .dotx, .docm, .dotm) inside an allowed folder, used as the template.
    template: z.string().trim().min(1).max(1024).optional(),
    // The values of a Markdown template's variables; template is then a .md file.
    variables: z.record(z.string().min(1).max(100), z.string().max(10_000)).optional(),
    // A template file that holds macros is refused unless stripMacros removes them. The tools write .docx only, so a document that keeps macros (.docm) cannot be made here:
    // the command line does it (astra create --allow-macros).
    stripMacros: z.boolean().optional(),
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
  }, { error: namingReplacements(REPLACED_NEW_DOCUMENT_FIELDS) })
  .strict();

export type NewDocumentInput = z.infer<typeof NewDocumentSchema>;

export const NEW_DOCUMENT_DESCRIPTION =
  `Create a new .docx from a template (${NEW_DOCUMENT_TEMPLATES.join('|')}; default blank) and open it in a session. ` +
  'template may also be the path of a Word file (.docx, .dotx, .docm, .dotm) in an allowed folder: the new document keeps its styles, margins and headers, Markdown composed onto it is appended, and a file with macros is refused unless stripMacros removes them (these tools write .docx only; astra create --allow-macros keeps macros in a .docm). ' +
  'template may also be a Markdown template (.md) in an allowed folder: front matter names the base (template:), the guide (style-guide:) and variables with defaults, the body uses them as {{name}}, and variables gives their values; one without a value is left as a placeholder [name] and listed in placeholdersRemaining. ' +
  'A template brings styles, page setup, header, footer and placeholders such as [Client name], all editable. ' +
  'outPath names a file inside an allowed folder (a folder that ASTra was given; only when it was given none, ./documents and the system temp folder) and writes the file at once; leave it out to work in memory (save_document then needs an outPath). An existing file is not overwritten without force:true (E_CONFLICT). ' +
  'page {size,orientation,margins} sets the paper as in pageSetup (size a name or "148x210mm", 1 to 22 inches a side). ' +
  'styleGuide (bundled name corporate|legal|technical|default, or an .md path in the document folder) attaches a house style: the new document takes the fonts, widow control and margin that the guide sets (a page.margins you give wins), later batches inherit its table, chart and callout defaults, and save_document reports styleWarnings; it cannot be removed. ' +
  'Returns {ok:true,path?,sessionId,revision,template,bytes}. Example {"outPath":"new-report.docx","template":"report"}';

type NewDocumentOk = {
  ok: true;
  /** Absent for a document made in memory (no outPath). */
  path?: string;
  sessionId: string;
  revision: number;
  template: string;
  bytes: number;
  /** Compact summary of the guide attached at creation (absent when none). */
  styleGuide?: StyleGuideSummary;
  /** Parser diagnostics of the attached guide (present only when attached). */
  styleGuideWarnings?: string[];
  /** The guide sections that took the built-in defaults because the guide leaves them out. Normal, so not a warning. */
  styleGuideDefaultsUsed?: string[];
  /** A page that is valid but a poor fit for the template, or what a Markdown template did not use (present only then). */
  warnings?: string[];
  /** For a Markdown template: what is left to fill. */
  placeholdersRemaining?: PlaceholderHit[];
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
  return { ok: false, code, message: pathsForModel(message), remedy: pathsForModel(remedy) };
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

/** As `validateDocPath`, with a refusal that says it is the template and not the new document. */
function validateTemplatePath(value: string, extensions: Parameters<typeof validateDocPath>[1]): string {
  try {
    return validateDocPath(value, extensions);
  } catch (err: unknown) {
    if (err instanceof Error) err.message = err.message.replace('Document path', 'Template path');
    throw err;
  }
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
  // A Markdown template says what it is built on, and brings the Markdown.
  let fromTemplate: (LoadedMarkdownTemplate & { path: string }) | undefined;
  const requested = parsed.data.template;
  if (requested !== undefined && isMarkdownTemplateRef(requested)) {
    try {
      const templatePath = validateTemplatePath(requested, ['.md', '.markdown']);
      fromTemplate = { ...loadMarkdownTemplate(templatePath, parsed.data.variables, getMcpAllowedRoots()), path: templatePath };
    } catch (err: unknown) {
      const missing = (err as NodeJS.ErrnoException | null)?.code === 'ENOENT';
      return newDocError(
        missing ? 'E_NOT_FOUND' : resolveNewDocumentCode(err, 'E_IO'),
        missing ? `new_document: no template file at "${requested}"` : `new_document: ${err instanceof Error ? err.message : String(err)}`,
        (err as { remedy?: string })?.remedy || 'Check the Markdown template path (inside an allowed folder).'
      );
    }
  } else if (parsed.data.variables !== undefined && Object.keys(parsed.data.variables).length > 0) {
    return newDocError('E_VALIDATION', 'new_document: variables are the values of a Markdown template.', 'Pass template as the path of a .md file, or fill placeholders with replace after creating.');
  }
  const template: string = fromTemplate?.template ?? requested ?? 'blank';
  const templateIsFile = isTemplateFileRef(template);
  if (!templateIsFile && !(NEW_DOCUMENT_TEMPLATES as readonly string[]).includes(template)) {
    const near = closestNames(template, NEW_DOCUMENT_TEMPLATES);
    return newDocError(
      'E_VALIDATION',
      `new_document: unknown template '${template}'${near.length > 0 ? ` (did you mean '${near[0]}'?)` : ''}`,
      `Retry with template as one of ${NEW_DOCUMENT_TEMPLATES.join('|')}, or as the path of a Word file (.docx, .dotx, .docm or .dotm) inside an allowed folder.`
    );
  }
  if (parsed.data.stripMacros === true && !templateIsFile) {
    return newDocError('E_VALIDATION', `new_document: stripMacros is for a template file with macros; the built-in template '${template}' has none.`, 'Omit stripMacros, or pass template as the path of a .dotm or .docm file.');
  }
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
  if (parsed.data.styleGuide !== undefined || fromTemplate?.styleGuide !== undefined) {
    guideRef = parsed.data.styleGuide ?? (fromTemplate?.styleGuide as string);
    if (guideRef.trim() === '') {
      return newDocError(
        'E_VALIDATION',
        'new_document: styleGuide is empty: guides cannot be detached — open a new session to work without a guide.',
        'Omit styleGuide to create a guide-free session, or pass a bundled guide name or guide file path.'
      );
    }
    try {
      resolvedGuide = resolveMcpStyleGuide(guideRef, {
        // A guide that a Markdown template names is read from the folder of the template.
        ...(parsed.data.styleGuide === undefined && fromTemplate ? { sessionFilePath: fromTemplate.path } : target !== undefined ? { sessionFilePath: target } : {}),
        inMemoryRemedy: 'pass outPath inside the folder that holds the guide file (the guide is read from the folder of the new document), or use a bundled guide name: corporate, legal, technical or default.',
      });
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
  if (templateIsFile) {
    // A Word file as the template: read inside the allowed folders like open_document, and only read.
    let bytes: Buffer;
    try {
      const templatePath = validateTemplatePath(template, TEMPLATE_FILE_EXTENSIONS);
      if (target !== undefined && path.resolve(target) === path.resolve(templatePath)) {
        return newDocError('E_VALIDATION', `new_document: outPath "${path.basename(target)}" is the template file itself, and a template is only read.`, 'Choose another outPath for the new document.');
      }
      bytes = await fsp.readFile(templatePath);
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : String(err);
      const missing = (err as NodeJS.ErrnoException | null)?.code === 'ENOENT';
      return newDocError(
        missing ? 'E_NOT_FOUND' : resolveNewDocumentCode(err, 'E_IO'),
        missing ? `new_document: no template file at "${template}"` : `new_document: ${msg}`,
        (err as { remedy?: string })?.remedy || 'Check the template path (inside an allowed folder), or use a built-in template name.'
      );
    }
    try {
      parser = DocxParser.createFromTemplateFile(bytes, {
        ...(parsed.data.stripMacros === true ? { stripMacros: true } : {}),
        ...(parsed.data.page !== undefined ? { page: parsed.data.page as NewPageOptions } : {}),
        ...(parsed.data.author !== undefined ? { author: parsed.data.author } : {}),
        ...(resolvedGuide !== undefined ? { guide: resolvedGuide.config } : {}),
      });
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : String(err);
      return newDocError(resolveNewDocumentCode(err, 'E_VALIDATION'), `new_document: template file failed: ${msg}`, /macro/i.test(msg) ? 'Retry with {"stripMacros":true} to remove the macros. These tools write .docx only; to keep macros in a .docm use astra create --allow-macros on the command line.' : (err as { remedy?: string })?.remedy || 'The template must be a Word document.');
    }
  } else
  try {
    parser = DocxParser.createNewDocument(template, {
      ...(parsed.data.page !== undefined ? { page: parsed.data.page as NewPageOptions } : {}),
      ...(resolvedGuide !== undefined ? { guide: resolvedGuide.config } : {}),
    });
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    return newDocError(
      resolveNewDocumentCode(err, 'E_IO'),
      `new_document: template build failed: ${msg}`,
      (err as { remedy?: string })?.remedy || 'Retry with template blank and report the template name.'
    );
  }

  let composed: ExecutionResult | undefined;
  if (fromTemplate) {
    try {
      composed = await composeDocument(parser, fromTemplate.markdown, {
        allowedDir: fromTemplate.folder,
        moreAllowedDirs: getMcpAllowedRoots(),
        ...(resolvedGuide !== undefined ? { styleGuide: resolvedGuide.config } : {}),
        templateVariables: fromTemplate,
      });
    } catch (err: unknown) {
      return newDocError(resolveNewDocumentCode(err, 'E_VALIDATION'), `new_document: ${err instanceof Error ? err.message : String(err)}`, (err as { remedy?: string })?.remedy || 'Fix the Markdown of the template.');
    }
    if (!composed.success) {
      const first = composed.errors[0];
      return newDocError('E_VALIDATION', `new_document: the Markdown of the template could not be composed: ${String(first?.error ?? 'unknown error')}`, first?.hint || 'Fix the Markdown of the template.');
    }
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
    const handle = target !== undefined ? await store.openDocument(target, parsed.data.sessionId, undefined, false, parsed.data.author) : await store.openBuffer(buf, 'new-document.docx', parsed.data.sessionId);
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
    // The sessions that were closed to make room, as open_document says: a model that used one would otherwise find it gone without a reason.
    const evicted = store.drainLastOpenEvicted();
    return {
      ok: true,
      ...(composed?.placeholdersRemaining ? { placeholdersRemaining: composed.placeholdersRemaining } : {}),
      ...(target !== undefined ? { path: target } : {}),
      sessionId: handle.sessionId,
      revision: handle.revision,
      template,
      bytes,
      ...(evicted.length > 0 ? { evicted } : {}),
      ...(parser.newDocumentWarnings.length + (composed?.warnings.length ?? 0) > 0 ? { warnings: [...parser.newDocumentWarnings, ...(composed?.warnings ?? [])] } : {}),
      ...(resolvedGuide !== undefined
        ? {
            styleGuide: summarizeStyleGuide(resolvedGuide.config),
            styleGuideWarnings: [...resolvedGuide.warnings],
            styleGuideDefaultsUsed: [...resolvedGuide.defaultsUsed],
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
