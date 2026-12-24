import * as fsp from 'fs/promises';
import { styleReport } from './style-report';
import * as path from 'path';
import { composeDocument, DocxParser, TEMPLATE_NAMES, type StyleGuideConfig } from '@attentionform/astra-engine/internal';
import { describePage, isMarkdownTemplateRef, isTemplateFileRef, loadMarkdownTemplate, summarizeStyleGuide, type LoadedMarkdownTemplate } from '@attentionform/astra-engine/internal';
import { CLI_NAME, EXIT_OK, type GlobalOpts, print, printJson, printStderr } from './output';
import { notePlaceholders, placeholdersOfWritten } from './placeholder-report';
import { failHuman, failWithCode, inferBatchCode, withGatedEngineOutput } from './errors';
import { pageOptionsFrom, readPageFlag, type PageFlags } from './page-flags';
import { projectDefaults, takePageDefaults } from './config-cmd';
import { hasHelpFlag, printCommandHelp, usage } from './usage';
import { writeDocx } from './io';
import { parserFromTemplateFile, templateRefusal } from './template-source';
import { allowedDirError, markdownFolders, resolveNamedGuide } from './named-files';

export const CREATE_TEMPLATES = TEMPLATE_NAMES;
export type CreateTemplate = (typeof CREATE_TEMPLATES)[number];

export async function cmdCreate(out: GlobalOpts, args: string[]): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'create');
  let dest: string | undefined;
  let templateRaw: string | undefined;
  const pageFlags: PageFlags = {};
  let fromMdRaw: string | undefined;
  let allowedDirRaw: string | undefined;
  let styleGuideRaw: string | undefined;
  let dollarMath = false;
  let force = false;
  let allowMacros = false;
  let stripMacros = false;
  const variables: Record<string, string> = {};
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    const page = readPageFlag('create', args, i, pageFlags);
    if (page !== null) {
      if ('error' in page) return usage(out, page.error);
      i = page.last;
      continue;
    }
    if (a === '--template') {
      const next = args[i + 1];
      if (next === undefined || next.length === 0 || next.startsWith('-')) {
        return usage(out, `create --template requires a value (${CREATE_TEMPLATES.join('|')})`);
      }
      templateRaw = args[++i];
    }
    else if (a.startsWith('--template=')) templateRaw = a.slice('--template='.length);
    else if (a === '--from-md') {
      const next = args[i + 1];
      if (next === undefined || next.length === 0 || next.startsWith('-')) {
        return usage(out, 'create --from-md requires a value (path to a Markdown file)');
      }
      fromMdRaw = args[++i];
    }
    else if (a.startsWith('--from-md=')) fromMdRaw = a.slice('--from-md='.length);
    else if (a === '--allowed-dir') {
      const next = args[i + 1];
      if (next === undefined || next.length === 0 || next.startsWith('-')) {
        return usage(out, 'create --allowed-dir requires a value (directory holding image/chart files)');
      }
      allowedDirRaw = args[++i];
    }
    else if (a.startsWith('--allowed-dir=')) allowedDirRaw = a.slice('--allowed-dir='.length);
    else if (a === '--style-guide') {
      const next = args[i + 1];
      if (next === undefined || next.length === 0 || next.startsWith('-')) {
        return usage(out, 'create --style-guide requires a value (bundled guide name or path to a style-guide.md file)');
      }
      styleGuideRaw = args[++i];
    }
    else if (a.startsWith('--style-guide=')) styleGuideRaw = a.slice('--style-guide='.length);
    else if (a === '--var' || a.startsWith('--var=')) {
      const raw = a === '--var' ? args[++i] : a.slice('--var='.length);
      const eq = raw?.indexOf('=') ?? -1;
      if (raw === undefined || eq < 1) return usage(out, `create --var takes name=value${raw === undefined ? '' : `, not "${raw}"`}`);
      variables[raw.slice(0, eq).trim()] = raw.slice(eq + 1);
    }
    else if (a === '--dollar-math') dollarMath = true;
    else if (a === '--force') force = true;
    else if (a === '--allow-macros') allowMacros = true;
    else if (a === '--strip-macros') stripMacros = true;
    else if (a.startsWith('--')) return usage(out, `create: unknown flag "${a}"`);
    else if (!dest) dest = a;
    else return usage(out, 'create takes exactly one <out.docx> argument');
  }
  if (!dest) return usage(out, 'create requires <out.docx>');
  if (fromMdRaw !== undefined && fromMdRaw.length === 0) {
    return usage(out, 'create --from-md requires a value (path to a Markdown file)');
  }
  if (allowedDirRaw !== undefined && allowedDirRaw.length === 0) {
    return usage(out, 'create --allowed-dir requires a value (directory holding image/chart files)');
  }
  const badFolder = allowedDirError('create', [allowedDirRaw]);
  if (badFolder !== undefined) return usage(out, badFolder);
  if (styleGuideRaw !== undefined && styleGuideRaw.length === 0) {
    return usage(out, 'create --style-guide requires a value (bundled guide name or path to a style-guide.md file)');
  }
  const project = projectDefaults();
  // A Markdown template of astra.json brings its own Markdown, so it does not apply to a call that brings some.
  if (templateRaw === undefined) {
    const fromConfig = project.peek('template');
    if (fromConfig !== undefined && !(fromMdRaw !== undefined && isMarkdownTemplateRef(fromConfig))) templateRaw = project.take('template', undefined);
  }
  // A Markdown template says itself what it is built on, and brings the Markdown.
  let fromTemplate: LoadedMarkdownTemplate | undefined;
  if (templateRaw !== undefined && isMarkdownTemplateRef(templateRaw)) {
    if (fromMdRaw !== undefined) return usage(out, 'create: a Markdown template brings its own Markdown, so leave --from-md out (or compose more into the document afterwards)');
    try {
      fromTemplate = loadMarkdownTemplate(templateRaw, variables, allowedDirRaw === undefined ? [] : [allowedDirRaw], { dollarMath });
    } catch (err: unknown) {
      return failHuman(out, err, { file: templateRaw, fallbackCode: 'E_IO', fallbackRemedy: 'check the Markdown template exists and is readable, then retry' });
    }
    fromMdRaw = templateRaw;
    styleGuideRaw ??= fromTemplate.styleGuide;
  } else if (Object.keys(variables).length > 0) {
    return usage(out, 'create --var fills the variables of a Markdown template: pass --template <file.md>. To fill placeholders of a document, use fill');
  }
  const template: string = fromTemplate?.template ?? templateRaw ?? 'blank';
  styleGuideRaw = project.take('styleGuide', styleGuideRaw);
  // The page of a Word file stays as it is, unless a flag asks for another.
  if (!isTemplateFileRef(fromTemplate?.template ?? templateRaw ?? 'blank')) takePageDefaults(project, pageFlags);
  project.note();
  const templateIsFile = isTemplateFileRef(template);
  const templateProblem = templateRefusal('create', template, dest, { allowMacros, stripMacros });
  if (templateProblem !== null) return usage(out, templateProblem);
  const pageOptions = pageOptionsFrom('create', pageFlags);
  if (pageOptions !== undefined && 'error' in pageOptions) return usage(out, pageOptions.error);
  if (!force) {
    try {
      await fsp.access(dest);
      return usage(out, `create: destination "${path.basename(dest)}" already exists (refusing to overwrite without --force)`);
    } catch {
      /* destination is free — proceed */
    }
  }
  let mdSource: string | undefined;
  if (fromTemplate !== undefined) mdSource = fromTemplate.markdown;
  else if (fromMdRaw !== undefined) {
    try {
      mdSource = await fsp.readFile(fromMdRaw, 'utf8');
    } catch (err: unknown) {
      return failHuman(out, err, {
        file: fromMdRaw,
        fallbackCode: 'E_IO',
        fallbackRemedy: 'check the Markdown path exists and is readable, then retry',
      });
    }
  }
  try {
    // Guide attach (fail-closed before any write): unknown names, jail
    // escapes, and remote URLs refuse with E_VALIDATION/E_SANDBOX. File
    // refs jail to --allowed-dir when one is in play, else cwd-anchored.
    let styleGuide: StyleGuideConfig | 'legacy' | undefined;
    let styleWarnings: string[] = [];
    let styleDefaultsUsed: string[] = [];
    if (styleGuideRaw === 'legacy') {
      // The pre-default look: grey table header, no header text colour.
      styleGuide = 'legacy';
    } else if (styleGuideRaw !== undefined) {
      try {
        const resolved = resolveNamedGuide(styleGuideRaw, allowedDirRaw);
        styleGuide = resolved.config;
        styleWarnings = [...resolved.warnings];
        styleDefaultsUsed = [...resolved.defaultsUsed];
        for (const w of resolved.warnings) printStderr(`${CLI_NAME}: WARNING: ${w}`);
      } catch (err: unknown) {
        const rawMsg = err instanceof Error ? err.message : String(err);
        return failWithCode(out, rawMsg, inferBatchCode(err, 'E_VALIDATION'), undefined, undefined, err);
      }
    }
    // Reuse the existing blank-doc builder (no new package edges): templates
    // are engine-owned, the CLI only gates + writes.
    let parser: DocxParser;
    if (templateIsFile) {
      // A Word file as a template: it is only read. Its own styles, margins and colours stay, except where a named guide sets them.
      const made = await parserFromTemplateFile(out, 'create', template, dest, { allowMacros, stripMacros }, pageOptions, styleGuide === 'legacy' ? undefined : styleGuide);
      if ('exit' in made) return made.exit;
      parser = made.parser;
    } else {
      parser = DocxParser.createNewDocument(template as CreateTemplate, {
        ...(pageOptions === undefined ? {} : { page: pageOptions }),
        ...(styleGuide !== undefined && styleGuide !== 'legacy' ? { guide: styleGuide } : {}),
      });
    }
    let appliedCount = 0;
    const composeWarnings: string[] = [];
    if (mdSource !== undefined) {
      // Same compose path as compose_document (strict schema gate, quotas,
      // structural checks, per-chunk atomic rollback, inline-span run
      // splitting). The fresh document must still hold the template seed.
      // Input errors throw before any write; runtime failures roll back per
      // chunk. Block image/chart refs resolve against --allowed-dir.
      const composed = await withGatedEngineOutput(out, () =>
        composeDocument(parser, mdSource as string, {
          ...markdownFolders(fromMdRaw, allowedDirRaw),
          ...(styleGuide !== undefined ? { styleGuide } : {}),
          ...(dollarMath ? { dollarMath: true } : {}),
          ...(fromTemplate ? { templateVariables: fromTemplate } : {}),
        })
      );
      if (!composed.success) {
        const first = composed.errors[0];
        const rawMessage = first ? String(first.error) : 'Markdown compose failed.';
        const hint = first && typeof first.hint === 'string' && first.hint ? first.hint : undefined;
        return failWithCode(
          out,
          rawMessage,
          inferBatchCode(rawMessage, 'E_VALIDATION'),
          undefined,
          hint ?? 'fix the flagged Markdown block and retry create --from-md',
          rawMessage
        );
      }
      appliedCount = composed.appliedCount;
      composeWarnings.push(...composed.warnings);
      for (const w of composeWarnings) printStderr(`${CLI_NAME}: WARNING: ${w}`);
    }
    const validation = await parser.validateOOXML({ officeVersion: out.officeVersion });
    if (!validation.ok) {
      return failHuman(out, templateIsFile ? `the document made from the template file "${path.basename(template)}" failed validation` : `fresh "${template}" template failed validation`, {
        fallbackCode: 'E_VALIDATION',
        fallbackRemedy: templateIsFile ? 'run astra validate on the template file; it has to be a valid Word document' : 'retry with --template blank and report the template name',
      });
    }
    const pageSummary = describePage((await parser.getAST()).sections[0]?.pageSetup)?.summary;
    for (const w of parser.newDocumentWarnings) printStderr(`${CLI_NAME}: WARNING: ${w}`);
    const written = parser.rezip();
    await writeDocx(dest, written);
    const placeholdersRemaining = mdSource !== undefined ? await placeholdersOfWritten(written, allowMacros ? { allowMacros: true } : undefined) : [];
    notePlaceholders(placeholdersRemaining);
    const fromMdSuffix = mdSource !== undefined ? `, fromMd=${path.basename(fromMdRaw as string)}, applied=${appliedCount}` : '';
    const styleFindings = await styleReport(out, written, styleGuide, styleWarnings, allowMacros ? { allowMacros: true } : {});
    print(out, `CREATED ${dest} (template=${template}${pageSummary ? `, page=${pageSummary.split(';')[0]}` : ''}${fromMdSuffix})`);
    printJson(out, {
      ok: true,
      file: dest,
      template,
      ...(fromTemplate ? { markdownTemplate: templateRaw } : {}),
      page: pageSummary,
      ...(parser.newDocumentWarnings.length > 0 ? { pageWarnings: parser.newDocumentWarnings } : {}),
      ...(mdSource !== undefined ? { fromMd: fromMdRaw, appliedCount, valid: true } : {}),
      ...(allowedDirRaw !== undefined ? { allowedDir: allowedDirRaw } : {}),
      ...(styleGuide === 'legacy' ? { styleGuide: 'legacy' } : styleGuide !== undefined ? { styleGuide: summarizeStyleGuide(styleGuide) } : {}),
      ...(styleFindings.length > 0 ? { styleWarnings: styleFindings } : {}),
      ...(styleDefaultsUsed.length > 0 ? { styleDefaultsUsed } : {}),
      ...(composeWarnings.length > 0 ? { composeWarnings } : {}),
      ...(placeholdersRemaining.length > 0 ? { placeholdersRemaining } : {}),
    });
    return EXIT_OK;
  } catch (err: unknown) {
    return failHuman(out, err, { file: dest, fallbackCode: 'E_IO' });
  }
}
