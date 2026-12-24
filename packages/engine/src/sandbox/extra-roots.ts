import { AsyncLocalStorage } from 'node:async_hooks';

/**
 * The folders that are allowed besides the built-in ones, as a delimiter-separated list.
 *
 * Normally this is the `ASTRA_EXTRA_DOC_ROOTS` variable of the process. A server that shares one process between several
 * clients (the session daemon) gives each client its own folders with `withExtraRoots`, so the folders of one client are
 * never allowed for another.
 */
interface Scope {
  dirs: string;
  /** These folders are all there is: no default folder of the server stands in when the list is empty. */
  only: boolean;
}

const scope = new AsyncLocalStorage<Scope>();

export function extraRootsSetting(): string {
  return scope.getStore()?.dirs ?? (process.env.ASTRA_EXTRA_DOC_ROOTS || '');
}

/** True inside `withOnlyRoots`. */
export function onlyRootsScoped(): boolean {
  return scope.getStore()?.only === true;
}

/** Runs `work` with exactly these extra folders (in place of the variable) for everything it starts. */
export function withExtraRoots<T>(dirs: readonly string[], delimiter: string, work: () => T): T {
  return scope.run({ dirs: dirs.join(delimiter), only: false }, work);
}

/**
 * Runs `work` with these folders and no other: not the variable, not `./documents` or the temporary folder, and with an empty list no folder
 * at all. This is the boundary of an agent toolkit, where one process serves people who must not read each other's files.
 */
export function withOnlyRoots<T>(dirs: readonly string[], delimiter: string, work: () => T): T {
  return scope.run({ dirs: dirs.join(delimiter), only: true }, work);
}

/** What to do about a path that was refused. An agent cannot start the server again, so inside a toolkit the answer names no option. */
export function folderRemedy(forOperator: string): string {
  return onlyRootsScoped() ? 'Use a file inside the folders you were given, by a path relative to them.' : forOperator;
}
