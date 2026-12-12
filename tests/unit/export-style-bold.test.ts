/** Bold that a character style gives is in the Markdown and HTML exports, as its italic is. */
import { describe, it, expect } from 'vitest';
import { Document } from '../../packages/engine/src/index';

const made = async (operations: unknown[]): Promise<Document> => {
  const doc = await Document.create();
  await doc.batch(operations as never);
  return doc;
};
const label = [
  { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Client: Acme Ltd', id: 'c' },
  { action: 'namedStyle', operation: 'apply', styleName: 'Strong', target: 'c', match: 'Client:' },
];

describe('bold of a character style in exports', () => {
  it('Markdown marks the words that take Strong', async () => {
    expect(await (await made(label)).toMarkdown()).toContain('**Client:** Acme Ltd');
  });

  it('HTML shows them bold', async () => {
    expect(await (await made(label)).toHtml()).toMatch(/<span style="font-weight: bold;[^"]*">Client:<\/span>/);
  });

  it('a heading is not marked bold for the bold of its paragraph style', async () => {
    const doc = await made([
      { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Summary', id: 'h' },
      { action: 'namedStyle', operation: 'apply', styleName: 'Heading 1', target: 'h' },
    ]);
    expect(await doc.toMarkdown()).toContain('# Summary');
    expect(await doc.toMarkdown()).not.toContain('**');
  });

  it('a header cell in Strong is not marked, since a header row is bold already', async () => {
    const cell = (text: string): string => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:rStyle w:val="Strong"/></w:rPr><w:t>${text}</w:t></w:r></w:p></w:tc>`;
    const xml = '<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>'
      + `<w:tr>${cell('Item')}</w:tr><w:tr>${cell('Pen')}</w:tr></w:tbl>`;
    const markdown = await (await made([{ action: 'insert', type: 'xml', anchor: 'end', xml }])).toMarkdown();
    expect(markdown).toContain('| Item |');
    expect(markdown).toContain('| **Pen** |');
  });
});
