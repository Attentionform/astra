/** The title of a table of contents is not a section: the text after the contents page is not "under Contents". */
import { describe, it, expect } from 'vitest';
import { Document } from '../../packages/engine/src/index';

describe('headings and the contents page', () => {
  it('leaves the text after the contents out of its path, in search and in the inspect text', async () => {
    const doc = await Document.create({ template: 'report', markdown: '# Annual Review\n\nOpening words.\n\n# Results\n\nResult words.\n' });
    expect((await doc.search('Opening words')).matches[0].headingPath).toEqual([]);
    expect((await doc.search('Result words')).matches[0].headingPath).toEqual(['Results']);
    const text = (await doc.read({ fidelity: 'compact' })).toonText;
    expect(text.split('\n').find((line) => line.includes('Opening words'))).not.toContain('Contents');
    await doc.close();
  });

  it('the outline keeps the headings above a contents title, as the other views do', async () => {
    const doc = await Document.create({ markdown: '# Annual Report\n\n## Contents\n\n## Revenue\n\nText.\n' });
    const id = (await doc.search('Contents')).matches[0].id;
    await doc.batch([{ action: 'namedStyle', operation: 'apply', styleName: 'TOCHeading', target: id }]);
    const outline = (await doc.read({ fidelity: 'outline' })).toonText;
    expect(outline.split('\n').find((line) => line.includes('Revenue'))).toContain('Annual Report');
    await doc.close();
  });
});
