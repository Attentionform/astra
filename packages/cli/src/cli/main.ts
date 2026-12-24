/**
 * The program's main: runs the command, stops the validator process that it may have started, and sets the exit code.
 * Shared by the npm entry (`cli.ts`) and the standalone entry (`standalone.ts`).
 */
import { closeNativeValidator } from '@attentionform/astra-engine/internal';
import { run } from './run';
import { isServeRequest } from './serve-cmd';
import { CLI_NAME, EXIT_FAIL, printStderr } from './output';

/**
 * Ends the program: stops the validator process that a command may have started, then lets the process exit with the code. A command that
 * is done must return to the shell on every runtime, so a watchdog forces the exit if something is still holding the event loop open.
 */
async function finish(code: number): Promise<void> {
  process.exitCode = code;
  const watchdog = setTimeout(() => process.exit(code), 3000);
  watchdog.unref();
  try {
    await closeNativeValidator();
  } catch {
    /* the exit code is already set; a validator that cannot be stopped is left to the watchdog */
  }
}


/** Runs the command line `argv` (without the program name) and ends the program with its exit code. */
export async function runMain(argv: string[]): Promise<void> {
  try {
    const code = await run(argv);
    // `astra mcp` returns as soon as it listens. The server then runs until its input ends, as `astra-mcp-server` does: ending the program
    // here would stop the server a few seconds after it started.
    if (code === 0 && argv[0] === 'mcp' && isServeRequest(argv)) process.exitCode = code;
    else await finish(code);
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    printStderr(`${CLI_NAME}: fatal: ${msg}`);
    await finish(EXIT_FAIL);
  }
}
