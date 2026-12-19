// A CLI error message loses a stack frame, not the words that follow "at".
import { describe, expect, it } from 'vitest';
import { cleanCliMessage } from '../../packages/cli/src/cli/errors';

describe('the message of a CLI error', () => {
  it('keeps a bracketed index that is part of the sentence', () => {
    expect(cleanCliMessage('Look at cell (index 1) for details.')).toBe('Look at cell (index 1) for details.');
    expect(cleanCliMessage('Failure occurred at async operation (index 0) after retry.')).toBe('Failure occurred at async operation (index 0) after retry.');
  });
  it('keeps what follows the word "at" when it is not a stack frame', () => {
    // The absolute path is still hidden, as in every CLI message.
    expect(cleanCliMessage('A lock is marked at /tmp/a/.astra-init.lock (owner pid 7 on this host).')).toBe('A lock is marked at <path> (owner pid 7 on this host).');
    expect(cleanCliMessage('Look at the header (first section).')).toBe('Look at the header (first section).');
  });

  it.each([
    'boom at Object.run (/app/dist/index.js:10:4)',
    'boom at async build (/app/dist/index.js:10:4)',
    'boom at new Parser (file:///app/dist/index.js:10:4)',
    'boom at Server.emit [as send] (node:events:524:28)',
    // V8 frames that have no file position.
    'boom at Array.map (<anonymous>)',
    'boom at Array.forEach (native)',
    'boom at async Promise.all (index 0)',
    'boom at eval (eval at run (file:///app/dist/index.js:10:4), <anonymous>:1:1)',
  ])('drops the stack frame in "%s"', (raw) => {
    expect(cleanCliMessage(raw)).toBe('boom');
  });
});
