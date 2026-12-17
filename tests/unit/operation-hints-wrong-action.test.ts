/** A refused operation says what to write instead, also when the name is one level down or the key lives in another action. */
import { describe, it, expect } from 'vitest';
import { Document } from '../../packages/engine/src/index';

const refusal = async (operation: object): Promise<string> => {
  const doc = await Document.create();
  try {
    await doc.batch([operation] as never);
  } catch (err) {
    return `${(err as Error).message} ${(err as { remedy?: string }).remedy ?? ''}`;
  }
  return '';
};

describe('hints for a wrong operation', () => {
  it('names the action when the given name is one of its operations', async () => {
    const said = await refusal({ action: 'insertTOC', anchor: 'end' });
    expect(said).toContain('"action":"field","operation":"insertTOC"');
    expect(said).not.toContain('Did you mean "insert"');
  });

  it('keeps the usual hint for a name that several actions use', async () => {
    expect(await refusal({ action: 'remove', target: 'x' })).toContain('Did you mean "delete"');
  });

  it('says which operation is wrong', async () => {
    const doc = await Document.create();
    const failed = await doc.batch([{ action: 'insert', type: 'paragraph', anchor: 'end', text: 'a' }, { action: 'remove', target: 'x' }] as never).catch((e: Error) => e.message);
    expect(failed).toContain('Batch failed at operation 1');
  });

  it.each(['styleName', 'styleId', 'paragraphStyle'])('says how to give an inserted paragraph a style, for the key %s', async (key) => {
    const said = await refusal({ action: 'insert', type: 'paragraph', anchor: 'end', text: 'Scope', [key]: 'Heading1' });
    expect(said).toContain('The paragraph style of a new paragraph is "style".');
    expect(said).not.toContain('Did you mean "type"');
  });
});
