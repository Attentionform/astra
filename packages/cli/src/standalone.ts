/**
 * Entry of the standalone program (a single-file binary). It runs the command line with no check of how the program was started, because
 * a compiled binary has no script path to look at. The npm entry is `cli.ts`.
 */
import { runMain } from './cli/main';

void runMain(process.argv.slice(2));
