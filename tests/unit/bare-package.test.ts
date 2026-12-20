// A valid document may declare no relationships namespace on its root, and may have no relationships part at all.
import AdmZip from 'adm-zip';
import { describe, expect, it } from 'vitest';
import { Document, validateDocxBuffer } from '../../packages/engine/src/index';

const RELS = 'word/_rels/document.xml.rels';
const link = 'see [the site](https://example.com)';
const end = { anchor: 'end', position: 'after' };

async function bare(without: 'namespace' | 'part'): Promise<Buffer> {
  const made = await (await Document.create({ markdown: 'plain words here\n' })).toBuffer();
  const zip = new AdmZip(made);
  if (without === 'part') {
    zip.deleteFile(RELS);
  } else {
    // Only the namespace of the text remains on the root, as small generators write it.
    const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    zip.updateFile('word/document.xml', Buffer.from(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${w}"><w:body><w:p><w:r><w:t>plain words here</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`));
  }
  return zip.toBuffer();
}

const operations: Record<string, (first: string) => object> = {
  'a link in a new paragraph': () => ({ action: 'insert', type: 'paragraph', text: link, markdown: true, ...end }),
  'a link in a table cell': () => ({ action: 'insert', type: 'table', rows: [['a', link]], ...end }),
  'the hyperlink operation': (first) => ({ action: 'hyperlink', operation: 'insert', target: first, url: 'https://example.com', text: 'plain' }),
  'a comment': (first) => ({ action: 'comment', operation: 'insert', target: first, text: 'a comment' }),
  'a footnote': (first) => ({ action: 'footnote', anchor: first, text: 'a note' }),
};

describe.each(['namespace', 'part'] as const)('a document without the relationships %s', (without) => {
  it.each(Object.keys(operations))('takes %s and stays valid', async (name) => {
    const doc = await Document.open(await bare(without));
    const first = (await doc.inspect()).match(/^([0-9A-F]{8}) \|/m)![1]!;
    const result = await doc.batch([operations[name]!(first)] as never);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    const report = await validateDocxBuffer(await doc.toBuffer());
    expect(report.ok, JSON.stringify(report).slice(0, 600)).toBe(true);
  });

  it('takes a composed link and stays valid', async () => {
    const doc = await Document.open(await bare(without));
    expect((await doc.compose(`${link}\n`)).success).toBe(true);
    const report = await validateDocxBuffer(await doc.toBuffer());
    expect(report.ok, JSON.stringify(report).slice(0, 600)).toBe(true);
  });
});

it('a dry run and a refused batch leave a document without the part as it was', async () => {
  const doc = await Document.open(await bare('part'));
  const insert = { action: 'insert', type: 'paragraph', text: 'more', ...end };
  await doc.batch([insert] as never, { dryRun: true });
  await expect(doc.batch([insert, { action: 'replace', target: 'FFFFFFF0', text: 'y' }] as never)).rejects.toThrow('not found');
  expect(new AdmZip(await doc.toBuffer()).getEntry(RELS)).toBeNull();
});

it('a text edit that needs no relationship adds no part to a document without one', async () => {
  const doc = await Document.open(await bare('part'));
  await doc.batch([{ action: 'insert', type: 'paragraph', text: 'more', ...end }] as never);
  expect(new AdmZip(await doc.toBuffer()).getEntry(RELS)).toBeNull();
});
