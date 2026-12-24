import { CLI_NAME, CLI_VERSION, EXIT_OK, type GlobalOpts, print, printJson } from './output';
import { failHuman, rememberTypedPaths } from './errors';
import { commandHelpText, printCommandHelp, printOperationHelp, printUsage, usage } from './usage';
import { cmdBatch } from './batch-cmd';
import { cmdAppend, cmdFill, cmdReplace } from './edit-verbs';
import { cmdInspect } from './inspect-cmd';
import { cmdValidate } from './validate-cmd';
import { cmdSanitize } from './sanitize-cmd';
import { cmdNormalize } from './normalize-cmd';
import { cmdExport } from './export-cmd';
import { cmdSearch } from './search-cmd';
import { cmdCreate } from './create-cmd';
import { cmdImport } from './import-cmd';
import { cmdCompose } from './compose-cmd';
import { cmdSkill } from './skill-cmd';
import { cmdGuide } from './guide-cmd';
import { cmdTemplate } from './template-cmd';
import { cmdConfig } from './config-cmd';
import { cmdDoctor } from './doctor-cmd';
import { cmdSession, runSessionDaemon, sessionDaemonRequested } from './session-cmd';
import { cmdStats } from './stats-cmd';
import { cmdVisual } from './visual-cmd';
import { isOfficeVersion, type OfficeVersion } from '@attentionform/astra-engine/internal';
import { officeVersionChoices, operationActions, resolveOfficeVersion, setDuplicateParaIdPolicy } from '@attentionform/astra-engine/internal';
import { isServeRequest, runServe } from './serve-cmd';
import { cmdMcp } from './mcp-cmd';
import { cmdSetup } from './setup-cmd';
import { cmdUpdate, terminalNotice } from './update-cmd';
import { forgetReadFiles } from './io';
import { cmdHistory, cmdPreviewRevert, cmdRedo, cmdRevert } from './history-cmd';

/**
 * Testable entrypoint: returns the process exit code instead of exiting.
 * Never throws for expected failures (fail-closed codes); unexpected throws
 * are caught and mapped to EXIT_FAIL.
 */
export async function run(argv: string[]): Promise<number> {
  forgetReadFiles();
  rememberTypedPaths(argv);
  // The MCP server and the worker take over standard input and output, so they are handled before the global flags.
  if (isServeRequest(argv)) return runServe(argv);
  // The background process of `astra session` (started by `session open`, never typed by hand).
  const daemonArgs = sessionDaemonRequested(argv);
  if (daemonArgs) return runSessionDaemon(daemonArgs.dir, daemonArgs.idleMs);
  const out: GlobalOpts = { json: false, verbose: false };
  const rest: string[] = [];
  let officeFlag: string | undefined;
  let officeFlagGiven = false;
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--json') out.json = true;
    else if (a === '--verbose') {
      out.verbose = true;
      // --verbose asks for the raw stacks: the engine adds them to its error text only in debug mode.
      process.env.ASTRA_DEBUG = process.env.ASTRA_DEBUG || '1';
    }
    else if (a === '--office-version') {
      officeFlagGiven = true;
      officeFlag = argv[i + 1];
      i++;
    } else if (a.startsWith('--office-version=')) {
      officeFlagGiven = true;
      officeFlag = a.slice('--office-version='.length);
    } else rest.push(a);
  }
  const [cmd, ...cmdArgs] = rest;
  // The Office schema version is resolved once here (flag, then ASTRA_OFFICE_VERSION, then Office2019)
  // and carried on `out` to every validation of this run, so every check uses the same target.
  if (officeFlagGiven && !isOfficeVersion(officeFlag)) {
    return usage(out, `invalid --office-version ${JSON.stringify(officeFlag ?? '')}; expected one of: ${officeVersionChoices()}`);
  }
  try {
    out.officeVersion = resolveOfficeVersion(officeFlag as OfficeVersion | undefined);
  } catch (err) {
    return usage(out, (err as Error).message);
  }
  if (cmd === undefined) return usage(out);
  // A save repairs paragraphs that share a w14:paraId and logs each one; --strict keeps the refusal.
  setDuplicateParaIdPolicy(cmdArgs.includes('--strict') ? 'refuse' : 'renumber');
  try {
    terminalNotice(out, cmd);
    switch (cmd) {
      case 'inspect':
        return await cmdInspect(out, cmdArgs);
      case 'validate':
        return await cmdValidate(out, cmdArgs);
      case 'sanitize':
        return await cmdSanitize(out, cmdArgs);
      case 'batch':
        return await cmdBatch(out, cmdArgs);
      case 'replace':
        return await cmdReplace(out, cmdArgs);
      case 'append':
        return await cmdAppend(out, cmdArgs);
      case 'fill':
        return await cmdFill(out, cmdArgs);
      case 'normalize':
        return await cmdNormalize(out, cmdArgs);
      case 'export':
        return await cmdExport(out, cmdArgs);
      case 'search':
        return await cmdSearch(out, cmdArgs);
      case 'create':
        return await cmdCreate(out, cmdArgs);
      case 'import':
        return await cmdImport(out, cmdArgs);
      case 'compose':
        return await cmdCompose(out, cmdArgs);
      case 'skill':
        return await cmdSkill(out, cmdArgs);
      case 'setup':
        return await cmdSetup(out, cmdArgs);
      case 'mcp':
        return await cmdMcp(out, cmdArgs);
      case 'guide':
        return await cmdGuide(out, cmdArgs);
      case 'template':
        return await cmdTemplate(out, cmdArgs);
      case 'config':
        return await cmdConfig(out, cmdArgs);
      case 'update':
        return await cmdUpdate(out, cmdArgs);
      case 'doctor':
        return await cmdDoctor(out, cmdArgs);
      case 'session':
        return await cmdSession(out, cmdArgs);
      case 'stats':
        return await cmdStats(out, cmdArgs);
      case 'visual':
        return await cmdVisual(out, cmdArgs);
      case 'history':
        return await cmdHistory(out, cmdArgs);
      case 'preview-revert':
        return await cmdPreviewRevert(out, cmdArgs);
      case 'revert':
        return await cmdRevert(out, cmdArgs);
      case 'redo':
        return await cmdRedo(out, cmdArgs);
      case '--version':
      case '-v':
      case 'version':
        print(out, `${CLI_NAME} ${CLI_VERSION}`);
        printJson(out, { ok: true, name: CLI_NAME, version: CLI_VERSION });
        return EXIT_OK;
      case '--help':
      case '-h':
      case 'help':
        if (cmdArgs.length === 0) return printUsage(out);
        // `help <action>`, and `help batch <action>` for the names that are commands as well (replace, fill).
        if (cmdArgs[0] === 'batch' && cmdArgs.length > 1) return printOperationHelp(out, cmdArgs[1]);
        if (operationActions().includes(cmdArgs[0]) && commandHelpText(cmdArgs[0]) === undefined) return printOperationHelp(out, cmdArgs[0]);
        if (['inspect', 'validate', 'sanitize', 'batch', 'replace', 'append', 'fill', 'normalize', 'export', 'search', 'create', 'import', 'compose', 'skill', 'mcp', 'setup', 'update', 'guide', 'template', 'config', 'doctor', 'session', 'stats', 'visual', 'history', 'preview-revert', 'revert', 'redo'].includes(cmdArgs[0])) {
          return printCommandHelp(out, cmdArgs[0]);
        }
        if (cmdArgs[0] === 'serve') return runServe(['serve', '--help']);
        return usage(out, `unknown help topic "${cmdArgs[0]}"`);
      default:
        return usage(out, `unknown command "${cmd}". Expected inspect|validate|sanitize|batch|replace|append|fill|normalize|export|search|create|import|compose|skill|guide|template|config|doctor|session|stats|visual|history|preview-revert|revert|redo|help|mcp|setup|update|serve.`);
    }
  } catch (err: unknown) {
    return failHuman(out, err, { fallbackCode: 'E_VALIDATION' });
  }
}
