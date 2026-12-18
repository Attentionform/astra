import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../src/index';

const DEEP = '- a\n  - b\n    - c\n      - d\n        - e\n\n1. x\n   1. y\n      1. z\n         1. w';

/** The list levels that paragraphs use and the numbering part does not define. */
async function undefinedLevels(doc: Document): Promise<string[]> {
  const zip = new AdmZip(await doc.toBuffer());
  const numbering = zip.getEntry('word/numbering.xml') ? zip.readAsText('word/numbering.xml') : '';
  const levels = new Map(
    [...numbering.matchAll(/<w:abstractNum [^>]*?w:abstractNumId="(\d+)".*?<\/w:abstractNum>/gs)].map((m) => [m[1], [...m[0].matchAll(/<w:lvl [^>]*?w:ilvl="(\d)"/g)].map((l) => l[1])]),
  );
  const nums = new Map([...numbering.matchAll(/<w:num [^>]*?w:numId="(\d+)".*?<w:abstractNumId w:val="(\d+)"/gs)].map((m) => [m[1], m[2]]));
  const used = [...zip.readAsText('word/document.xml').matchAll(/<w:ilvl w:val="(\d)"\/><w:numId w:val="(\d+)"/g)];
  expect(used.length).toBeGreaterThan(0);
  return used.filter(([, level, num]) => !levels.get(nums.get(num) ?? '')?.includes(level)).map(([, level, num]) => `${num}:${level}`);
}

describe('the lists of composed Markdown are defined in the saved file', () => {
  it('defines every level of a deep list composed into a document', async () => {
    const doc = await Document.create();
    await doc.compose(DEEP);
    expect(await undefinedLevels(doc)).toEqual([]);
  });

  it('defines them when the Markdown comes with create', async () => {
    expect(await undefinedLevels(await Document.create({ markdown: DEEP }))).toEqual([]);
  });

  it('defines them in an opened file and after a second compose', async () => {
    const doc = await Document.open(await (await Document.create()).toBuffer());
    await doc.compose('Before.');
    await doc.compose(DEEP);
    await doc.compose('After.\n\n' + DEEP);
    expect(await undefinedLevels(doc)).toEqual([]);
  });

  it('defines them in a file that has no numbering part', async () => {
    const zip = new AdmZip(await (await Document.create()).toBuffer());
    zip.deleteFile('word/numbering.xml');
    zip.updateFile('word/_rels/document.xml.rels', Buffer.from(zip.readAsText('word/_rels/document.xml.rels').replace(/<Relationship [^>]*numbering\.xml"\/>/, '')));
    zip.updateFile('[Content_Types].xml', Buffer.from(zip.readAsText('[Content_Types].xml').replace(/<Override PartName="\/word\/numbering\.xml"[^>]*\/>/, '')));
    const doc = await Document.open(zip.toBuffer());
    await doc.compose(DEEP);
    expect(await undefinedLevels(doc)).toEqual([]);
  });

  it('keeps a list that a batch made before the compose', async () => {
    const doc = await Document.create({ markdown: 'First.\n\nSecond.' });
    const id = /^(\S+) \|.*First\./m.exec(await doc.inspect())![1];
    await doc.batch([{ action: 'list', operation: 'create', target: id, listType: 'numbered' }]);
    await doc.compose(DEEP);
    expect(await undefinedLevels(doc)).toEqual([]);
  });
});

/** Where the text of each level of the list definitions starts, in twips. */
async function indents(doc: Document): Promise<number[][]> {
  const numbering = new AdmZip(await doc.toBuffer()).readAsText('word/numbering.xml');
  return [...numbering.matchAll(/<w:abstractNum [^>]*>.*?<\/w:abstractNum>/gs)].map((m) => [...m[0].matchAll(/<w:ind w:left="(\d+)"/g)].map((i) => Number(i[1])));
}

const steps = (lefts: number[]): number[] => [...new Set(lefts.slice(1).map((left, i) => left - lefts[i]))];

describe('deep levels continue the indents of the levels above them', () => {
  for (const template of ['blank', 'research-paper', 'research-paper-two-column']) {
    it(`indents all nine levels of a list in a ${template} document by one step`, async () => {
      const doc = await Document.create({ template });
      await doc.compose(DEEP);
      const lists = await indents(doc);
      // The first two are the bullet and the numbered list; the third numbers headings.
      expect(lists.length).toBeGreaterThan(1);
      for (const lefts of lists.slice(0, 2)) expect([lefts.length, steps(lefts)]).toEqual([9, [360]]);
    });
  }

  it('continues the step of a list from an opened file that stops at level 3', async () => {
    const zip = new AdmZip(await (await Document.create()).toBuffer());
    const short = zip.readAsText('word/numbering.xml').replace(/<w:lvl w:ilvl="[3-8]".*?<\/w:lvl>/gs, '');
    zip.updateFile('word/numbering.xml', Buffer.from(short));
    const doc = await Document.open(zip.toBuffer());
    await doc.compose(DEEP);
    for (const lefts of (await indents(doc)).slice(0, 2)) expect([lefts.length, steps(lefts)]).toEqual([9, [360]]);
  });
});
