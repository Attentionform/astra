import * as path from 'path';
import { styleReport } from './style-report';
import { composeDocument, DocxParser, type StyleGuideConfig } from '@attentionform/astra-engine/internal';
import { BASELINE_MAX_ERRORS, commitStateIfDiffersFromHead, summarizeStyleGuide } from '@attentionform/astra-engine/internal';
import { CLI_NAME, EXIT_OK, type GlobalOpts, print, printJson, printStderr } from './output';
import { notePlaceholders, placeholdersOfWritten } from './placeholder-report';
import { classifyFileReadError, failHuman, failWithCode, inferBatchCode, withGatedEngineOutput } from './errors';
import { hasHelpFlag, printCommandHelp, usage } from './usage';
import { macroFlagsUsageError, macroOptsFromFlags, macroOutputRefusal, macroStripNameRefusal, readDocx, readStdinText, writeDocx } from './io';
import { judgeGate, refuses, introducedText, toleratedFields, toleratedNote, type ToleratedVerdict } from './baseline-gate';
import { extrasRecord, hasHistorySidecar, recordBatchRevision, refuseWhenHistoryBusy, trackedExtras } from './history-support';
import { type BackupState, ensureBackupCopy, resolveBackupPath } from './batch-cmd';
import * as fsp from 'fs/promises';
import * as fs from 'fs';
import { allowedDirError, markdownFolders, resolveNamedGuide } from './named-files';
import { projectDefaults } from './config-cmd';

const VALUE_FLAGS = ['--anchor', '--position', '--out', '--allowed-dir', '--style-guide'] as const;

/** The ids of the live nodes, in document order. */
async function liveIds(parser: DocxParser): Promise<string[]> {
  const ast = await parser.getAST();
  return ast.sections.flatMap((section) => section.nodes.map((node) => node.id));
}

/**
 * `astra compose <docx> <file.md|->`: adds Markdown to a document that exists. It is the command-line side of the MCP tool
 * `compose_document`: the same compose function places the new blocks at `--anchor` (a node id, `start` or `end`) on the
 * `--position` side, the result goes through the same validation gate as `batch`, and the write is recorded in the history.
 */
export async function cmdCompose(out: GlobalOpts, args: string[]): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'compose');
  const positional: string[] = [];
  const values: Partial<Record<(typeof VALUE_FLAGS)[number], string>> = {};
  let dollarMath = false;
  let replaceBody = false;
  let force = false;
  let noHistory = false;
  let strict = false;
  let allowMacros = false;
  let stripMacros = false;
  let backupGiven = false;
  let backupRaw: string | undefined;
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    const eq = a.indexOf('=');
    const name = a.startsWith('--') && eq > 0 ? a.slice(0, eq) : a;
    if ((VALUE_FLAGS as readonly string[]).includes(name)) {
      const value = eq > 0 && a.startsWith('--') ? a.slice(eq + 1) : args[i + 1];
      if (value === undefined || value.length === 0 || (eq < 0 && value.startsWith('-'))) {
        return usage(out, `compose ${name} requires a value`);
      }
      if (eq < 0) i++;
      values[name as (typeof VALUE_FLAGS)[number]] = value;
    } else if (a === '--dollar-math') dollarMath = true;
    else if (a === '--replace-body') replaceBody = true;
    else if (a === '--force') force = true;
    else if (a === '--no-history') noHistory = true;
    else if (a === '--strict') strict = true;
    else if (a === '--allow-macros') allowMacros = true;
    else if (a === '--strip-macros') stripMacros = true;
    else if (a === '--backup') {
      backupGiven = true;
      const next = args[i + 1];
      if (next !== undefined && next.length > 0 && !next.startsWith('-')) backupRaw = args[++i];
    } else if (a.startsWith('--backup=')) {
      backupGiven = true;
      backupRaw = a.slice('--backup='.length);
      if (backupRaw.length === 0) return usage(out, 'compose --backup requires a path value or bare --backup for the default <input>.bak.docx');
    } else if (a === '-') positional.push(a);
    else if (a.startsWith('-')) return usage(out, `compose: unknown flag "${a}"`);
    else positional.push(a);
  }
  if (positional.length !== 2) return usage(out, 'compose takes exactly two arguments: <docx> and <file.md|->');
  const [file, mdPath] = positional;
  if (allowMacros && stripMacros) return usage(out, macroFlagsUsageError());
  const badFolder = allowedDirError('compose', [values['--allowed-dir']]);
  if (badFolder !== undefined) return usage(out, badFolder);
  const anchor = values['--anchor'];
  const position = values['--position'];
  if (position !== undefined && position !== 'before' && position !== 'after') {
    return usage(out, `compose --position must be before or after (got "${position}")`);
  }
  if (position !== undefined && anchor === undefined) {
    return usage(out, 'compose --position needs --anchor <nodeId|start|end>; without an anchor the Markdown goes after the last node');
  }
  const macroOpts = macroOptsFromFlags({ allowMacros, stripMacros });
  const target = values['--out'] ?? file;
  if (!force && values['--out'] !== undefined && fs.existsSync(target)) {
    return usage(out, `compose: --out target "${path.basename(target)}" already exists (refusing to overwrite without --force)`);
  }
  if (stripMacros) {
    const refusal = macroStripNameRefusal('compose', target, 'write the result to a .docx with --out <name>.docx, or use --allow-macros to keep the macro parts in the .docm');
    if (refusal !== null) return usage(out, refusal);
  }

  let markdown: string;
  try {
    markdown = mdPath === '-' ? await readStdinText() : await fsp.readFile(mdPath, 'utf8');
  } catch (err: unknown) {
    return failHuman(out, err, { file: mdPath, fallbackCode: 'E_IO', fallbackRemedy: 'check the Markdown path exists and is readable, then retry' });
  }
  let buf: Buffer;
  try {
    buf = await readDocx(file);
  } catch (err: unknown) {
    return failHuman(out, err, { file, fallbackCode: 'E_IO' });
  }

  let styleGuide: StyleGuideConfig | 'legacy' | undefined;
  let styleWarnings: string[] = [];
  let styleDefaultsUsed: string[] = [];
  const project = projectDefaults();
  const guideRaw = project.take('styleGuide', values['--style-guide']);
  project.note();
  if (guideRaw === 'legacy') styleGuide = 'legacy';
  else if (guideRaw !== undefined) {
    try {
      const resolved = resolveNamedGuide(guideRaw, values['--allowed-dir']);
      styleGuide = resolved.config;
      styleWarnings = [...resolved.warnings];
      styleDefaultsUsed = [...resolved.defaultsUsed];
      for (const w of resolved.warnings) printStderr(`${CLI_NAME}: WARNING: ${w}`);
    } catch (err: unknown) {
      return failWithCode(out, err instanceof Error ? err.message : String(err), inferBatchCode(err, 'E_VALIDATION'), undefined, undefined, err);
    }
  }

  let parser: DocxParser;
  let beforeIds: Set<string>;
  try {
    parser = new DocxParser(buf, macroOpts);
    beforeIds = new Set(await liveIds(parser));
  } catch (err: unknown) {
    const read = classifyFileReadError(err, file);
    if (read !== undefined) return failWithCode(out, read.message, read.code, undefined, read.remedy, err);
    return failHuman(out, err, { file, fallbackCode: 'E_IO' });
  }

  const backupState: BackupState = { path: backupGiven ? resolveBackupPath(file, backupRaw) : undefined, done: false };
  let composed: Awaited<ReturnType<typeof composeDocument>>;
  try {
    composed = await withGatedEngineOutput(out, () =>
      composeDocument(parser, markdown, {
        ...markdownFolders(mdPath, values['--allowed-dir']),
        ...(styleGuide !== undefined ? { styleGuide } : {}),
        ...(dollarMath ? { dollarMath: true } : {}),
        ...(anchor !== undefined ? { anchor } : {}),
        ...(position !== undefined ? { position } : {}),
        ...(replaceBody ? { body: 'replace' as const } : {}),
      }),
    );
  } catch (err: unknown) {
    return failWithCode(out, err instanceof Error ? err.message : String(err), inferBatchCode(err, 'E_VALIDATION'), undefined, undefined, err);
  }
  if (!composed.success) {
    const first = composed.errors[0];
    const message = first ? String(first.error) : 'Markdown compose failed.';
    const hint = first && typeof first.hint === 'string' && first.hint ? first.hint : undefined;
    return failWithCode(out, message, inferBatchCode(message, 'E_VALIDATION'), undefined, hint ?? 'fix the flagged Markdown block and retry; nothing was written', message);
  }
  for (const w of composed.warnings) printStderr(`${CLI_NAME}: WARNING: ${w}`);

  let tolerated: ToleratedVerdict | undefined;
  // One build for the request: the validator checks the bytes that are written.
  let checkedBytes: Buffer | undefined;
  try {
    const nameRefusal = macroOutputRefusal('compose', target, parser.getMacroParts(), stripMacros);
    if (nameRefusal !== null) return usage(out, nameRefusal);
    const { bytes, validation } = await withGatedEngineOutput(out, () => parser.buildChecked({ maxErrors: BASELINE_MAX_ERRORS, officeVersion: out.officeVersion }));
    checkedBytes = bytes;
    const verdict = await judgeGate(validation, strict, () => buf, out.officeVersion);
    if (verdict.kind === 'tolerated') tolerated = verdict;
    if (refuses(verdict)) {
      const first = validation.errors[0] as { description?: unknown; message?: unknown } | undefined;
      const text = (typeof first?.description === 'string' && first.description) || (typeof first?.message === 'string' && first.message) || 'OOXML invalid';
      return failWithCode(
        out,
        verdict.kind === 'introduced' ? `compose applied but ${introducedText(verdict, String(text).slice(0, 500))}` : `compose applied but validation fails, nothing written: ${String(text).slice(0, 500)}.`,
        'E_VALIDATION',
        undefined,
        'fix the flagged Markdown and retry',
        JSON.stringify(validation.errors.slice(0, 3)),
      );
    }
  } catch (err: unknown) {
    if (err instanceof Error && err.message.includes('macro/active content parts')) return failHuman(out, err, { file, fallbackCode: 'E_VALIDATION' });
    return failWithCode(out, err instanceof Error ? err.message : String(err), inferBatchCode(err, 'E_VALIDATION'), undefined, 'nothing was written', err);
  }

  const busy = await refuseWhenHistoryBusy(out, { file, target, noHistory });
  if (busy !== undefined) return busy;
  const backupCode = await ensureBackupCopy(out, file, buf, target, backupState);
  if (backupCode !== undefined) return backupCode;
  const recordHistory = !noHistory && path.resolve(target) === path.resolve(file) && hasHistorySidecar(file);
  if (recordHistory) {
    const before = new DocxParser(buf, macroOpts);
    await commitStateIfDiffersFromHead(file, before.readDocumentXml(), 'compose: state before', extrasRecord(trackedExtras(before.capturePackageSnapshot())));
  }
  const buffer = checkedBytes ?? parser.rezip();
  try {
    await writeDocx(target, buffer);
  } catch (err: unknown) {
    return failWithCode(out, err instanceof Error ? err.message : String(err), 'E_IO', undefined, 'check the output directory is writable, then retry (nothing was written)', err);
  }
  const history = recordHistory
    ? await recordBatchRevision({ file, target, parser: new DocxParser(buffer, macroOpts), message: `compose: ${composed.appliedCount} operation${composed.appliedCount === 1 ? '' : 's'}`, noHistory })
    : null;

  // Compose names each new block as the saved file does.
  const createdNodeIds = (await liveIds(parser)).filter((id) => !beforeIds.has(id));
  if (tolerated) printStderr(`${CLI_NAME}: NOTE: ${toleratedNote(tolerated)}`);
  const placeholdersRemaining = await placeholdersOfWritten(buffer, macroOpts);
  notePlaceholders(placeholdersRemaining);
  const place =
    composed.sampleBody === 'replaced' ? ', replaced the sample body' : composed.sampleBody === 'appended' ? ', appended after the sample body' : anchor !== undefined ? `, ${position ?? 'after'} ${anchor}` : ', at the end';
  print(out, `COMPOSED ${mdPath === '-' ? 'stdin' : mdPath} -> ${target} (applied=${composed.appliedCount}, new nodes=${createdNodeIds.length}${place})`);
  if (createdNodeIds.length > 0) print(out, `new node ids: ${createdNodeIds.slice(0, 40).join(', ')}${createdNodeIds.length > 40 ? `, ... (${createdNodeIds.length - 40} more)` : ''}`);
  const styleFindings = await styleReport(out, buffer, styleGuide, styleWarnings, macroOpts);
  printJson(out, {
    ok: true,
    command: 'compose',
    file,
    output: target,
    appliedCount: composed.appliedCount,
    createdNodeIds,
    ...(anchor !== undefined ? { anchor, position: position ?? 'after' } : {}),
    valid: true,
    ...(composed.sampleBody !== undefined ? { sampleBody: composed.sampleBody } : {}),
    ...(composed.warnings.length > 0 ? { composeWarnings: composed.warnings } : {}),
    ...(placeholdersRemaining.length > 0 ? { placeholdersRemaining } : {}),
    ...(styleGuide === 'legacy' ? { styleGuide: 'legacy' } : styleGuide !== undefined ? { styleGuide: summarizeStyleGuide(styleGuide) } : {}),
    ...(styleFindings.length > 0 ? { styleWarnings: styleFindings } : {}),
    ...(styleDefaultsUsed.length > 0 ? { styleDefaultsUsed } : {}),
    ...(history ? { history } : {}),
    ...toleratedFields(tolerated),
    ...(backupState.path !== undefined ? { backup: backupState.path } : {}),
  });
  return EXIT_OK;
}
