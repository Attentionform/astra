/** What the help says about input and addresses is what the program takes. */
import { describe, it, expect } from 'vitest';
import { commandHelpText } from '../../packages/cli/src/cli/usage';
import { describeOperation, operationHelp } from '../../packages/engine/src/operation-reference';

describe('help text', () => {
  it('create and import list the same Markdown', () => {
    const list = (command: string) => commandHelpText(command)!.replace(/\s+/g, ' ').match(/Supported input: .*?writes nothing\./)![0];
    expect(list('create')).toBe(list('import'));
    expect(list('create')).toContain('task lists');
  });

  it('names a header table the way the program takes it', () => {
    const reference = `${operationHelp('table')} ${JSON.stringify(describeOperation('table'))}`;
    expect(reference).toContain('header:table:1');
    expect(reference).not.toMatch(/header\.table:/);
  });
});
