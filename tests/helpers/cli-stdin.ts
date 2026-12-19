// `batch - --stream` reads its batches from stdin, so a test has to give the command line one.
import { Readable } from 'node:stream';
import { run } from '../../packages/cli/src/cli';

export async function runWithStdin(args: string[], input: string): Promise<number> {
  const real = Object.getOwnPropertyDescriptor(process, 'stdin')!;
  Object.defineProperty(process, 'stdin', { value: Readable.from([input]), configurable: true });
  try {
    return await run(args);
  } finally {
    Object.defineProperty(process, 'stdin', real);
  }
}
