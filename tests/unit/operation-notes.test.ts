/**
 * The rules of an action that the execute_batch description no longer carries (trim of the tool descriptions) are in the answer of describe_operation as `notes`.
 */
import { describe, it, expect } from 'vitest';
import { describeOperation } from '../../packages/engine/src/operation-reference';
import { operationActions } from '../../packages/engine/src/internal';

describe('describe_operation notes', () => {
  const withNotes = ['trackedChange', 'comment', 'insert', 'equation', 'footnote', 'chart', 'style', 'replace', 'image', 'callout', 'section', 'pageSetup', 'headerFooter'];

  it('every action that has notes is a real action, and the notes are plain strings', () => {
    for (const action of withNotes) {
      expect(operationActions(), action).toContain(action);
      const notes = describeOperation(action).notes as string[] | undefined;
      expect(Array.isArray(notes), action).toBe(true);
      expect(notes!.every((n) => typeof n === 'string' && n.length > 10), action).toBe(true);
    }
  });

  it('an action without rules has no notes field', () => {
    expect('notes' in describeOperation('watermark')).toBe(false);
  });

  it('the facts that were in the description are here', () => {
    const text = (a: string) => JSON.stringify(describeOperation(a).notes);
    expect(text('image')).toContain('914400');
    expect(text('image')).toContain('aspect ratio');
    expect(text('pageSetup')).toContain('Letter');
    expect(text('pageSetup')).toContain('twips');
    expect(text('headerFooter')).toContain('NUMPAGES');
    expect(text('trackedChange')).toContain('any id of a change selects the whole change');
    expect(text('callout')).toContain('rose');
    expect(text('replace')).toContain('a cell, a table id');
  });
});
