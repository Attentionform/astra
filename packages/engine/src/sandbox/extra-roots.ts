import { AsyncLocalStorage } from 'node:async_hooks';

/**
 * The folders that are allowed besides the built-in ones, as a delimiter-separated list.
 *
 * Normally this is the `ASTRA_EXTRA_DOC_ROOTS` variable of the process. A server that shares one process between several
 * clients (the session daemon) gives each client its own folders with `withExtraRoots`, so the folders of one client are
 * never allowed for another.
 */
const scope = new AsyncLocalStorage<string>();

export function extraRootsSetting(delimiter: string): string {
  return scope.getStore() ?? (process.env.ASTRA_EXTRA_DOC_ROOTS || '');
}

/** Runs `work` with exactly these extra folders (in place of the variable) for everything it starts. */
export function withExtraRoots<T>(dirs: readonly string[], delimiter: string, work: () => T): T {
  return scope.run(dirs.join(delimiter), work);
}
