/**
 * Running headless LibreOffice for one PDF, shared by the PDF export and the page images: one time limit for all attempts,
 * and the whole process tree ended when it runs out.
 */
import { spawn, type ChildProcess } from 'child_process';
import { killProcessTree } from './ps-runner';

/** The time limit of one PDF: every attempt at it takes from the same limit. */
export interface RenderClock {
  readonly limitMs: number;
  /** Milliseconds left, never below 0. */
  left(): number;
}

export function renderClock(limitMs: number): RenderClock {
  const end = Date.now() + limitMs;
  return { limitMs, left: () => Math.max(0, end - Date.now()) };
}

/** The time limit ran out. */
export class RenderTimeoutError extends Error {
  constructor(limitMs: number) {
    super(`LibreOffice did not finish within ${limitMs} ms`);
    this.name = 'RenderTimeoutError';
  }
}

/** A start can fail because another one holds the profile; such a failure is quick and is tried again. */
const MAX_ATTEMPTS = 3;
const MAX_STDERR_BYTES = 8 * 1024;
/** How long to wait for the killed processes to be gone before the caller removes their files. */
const KILL_WAIT_MS = 2000;

/**
 * A `detached` program does not get the Ctrl-C or the stop signal that this one gets, and nothing would end it once this
 * program is gone. So while one runs, this program ends it on those signals and on its own exit.
 */
const running = new Set<ChildProcess>();
/** Ended because this program was told to stop: such a run is not tried again. */
const stopped = new WeakSet<ChildProcess>();
const STOP_SIGNALS = ['SIGINT', 'SIGTERM', 'SIGHUP'] as const;

class RenderStoppedError extends Error {
  constructor() {
    super('LibreOffice was stopped because this program was told to stop');
    this.name = 'RenderStoppedError';
  }
}

/** True when the run was ended from outside (time limit, or this program told to stop): another attempt would not help. */
export function endedEarly(err: unknown): boolean {
  return err instanceof RenderTimeoutError || err instanceof RenderStoppedError;
}

function endRunning(): void {
  for (const child of running) {
    stopped.add(child);
    killProcessTree(child);
  }
}

function onStopSignal(signal: NodeJS.Signals): void {
  endRunning();
  process.removeListener(signal, onStopSignal);
  // With no other listener the signal would have ended this program: send it again, so that it still does.
  if (process.listenerCount(signal) === 0) process.kill(process.pid, signal);
}

function watch(child: ChildProcess): () => void {
  // A signal removes its listener; a host that lives on needs it back for the next run.
  for (const signal of STOP_SIGNALS) if (!process.listeners(signal).includes(onStopSignal)) process.on(signal, onStopSignal);
  if (running.size === 0) process.on('exit', endRunning);
  running.add(child);
  return () => {
    running.delete(child);
    if (running.size > 0) return;
    for (const signal of STOP_SIGNALS) process.removeListener(signal, onStopSignal);
    process.removeListener('exit', endRunning);
  };
}

function runOnce(binary: string, args: string[], clock: RenderClock): Promise<void> {
  return new Promise((resolve, reject) => {
    // `detached` gives the program a process group of its own, so that its helpers can be ended with it.
    const child = spawn(binary, args, { stdio: ['ignore', 'ignore', 'pipe'], detached: process.platform !== 'win32', windowsHide: true });
    const unwatch = watch(child);
    let stderr = '';
    child.stderr?.on('data', (d) => {
      if (stderr.length < MAX_STDERR_BYTES) stderr += d.toString().slice(0, MAX_STDERR_BYTES - stderr.length);
    });

    let settled = false;
    let timedOut = false;
    const settle = (err?: Error): void => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      unwatch();
      if (err) reject(err);
      else resolve();
    };
    const timer = setTimeout(() => {
      timedOut = true;
      killProcessTree(child);
      // `close` follows the kill; if it never does, do not hang the caller.
      setTimeout(() => settle(new RenderTimeoutError(clock.limitMs)), KILL_WAIT_MS).unref();
    }, clock.left());

    child.on('close', (code) => {
      if (timedOut) settle(new RenderTimeoutError(clock.limitMs));
      else if (stopped.has(child)) settle(new RenderStoppedError());
      else settle(code === 0 ? undefined : new Error(`LibreOffice exited with code ${code}: ${stderr.trim()}`));
    });
    child.on('error', (err) => settle(err));
  });
}

/**
 * Runs `soffice` with `args`, trying a failed start again while the time limit allows. Rejects with the last failure, or with
 * `RenderTimeoutError` when the limit ran out.
 */
export async function runSoffice(binary: string, args: string[], clock: RenderClock): Promise<void> {
  let last: unknown = new RenderTimeoutError(clock.limitMs);
  for (let attempt = 1; attempt <= MAX_ATTEMPTS; attempt++) {
    if (clock.left() === 0) throw new RenderTimeoutError(clock.limitMs);
    try {
      await runOnce(binary, args, clock);
      return;
    } catch (err: unknown) {
      if (endedEarly(err)) throw err;
      last = err;
      if (attempt < MAX_ATTEMPTS) await new Promise((r) => setTimeout(r, Math.min(250 * attempt, clock.left())));
    }
  }
  throw last;
}
