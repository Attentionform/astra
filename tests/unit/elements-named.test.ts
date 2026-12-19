// The shared pass over the tree answers what getElementsByTagName answers, on files from Word and after every kind of
// change to a tree.
import { describe, expect, it } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import { DOMParser } from '@xmldom/xmldom';
import { DocxParser } from '@attentionform/astra-engine';
import { elementsNamed } from '../../packages/engine/src/ooxml/elements-named';

const FIXTURES = path.resolve(__dirname, '../fixtures');
const walk = (dir: string): string[] =>
  fs.readdirSync(dir, { withFileTypes: true }).flatMap((e) => (e.isDirectory() ? walk(path.join(dir, e.name)) : e.name.endsWith('.docx') ? [path.join(dir, e.name)] : []));

const rootsOf = (dom: Document) => [dom, dom.documentElement, dom.getElementsByTagName('w:body')[0]].filter(Boolean) as Array<Document | Element>;
const TAGS = ['*', 'w:p', 'w:r', 'w:t', 'w:body', 'w:sectPr', 'w:bookmarkStart', 'w:fldChar', 'w:tbl', 'none:such'];

/** Asks twice, so that the second answer comes from the lists the first one kept. */
const sameAsLibrary = (root: Document | Element, label: string) => {
  for (let ask = 0; ask < 2; ask++) {
    for (const tag of TAGS) {
      const mine = elementsNamed(root, tag);
      const library = Array.from(root.getElementsByTagName(tag));
      expect(mine.length, `${label} ${tag}`).toBe(library.length);
      expect(mine.every((element, i) => element === library[i]), `${label} ${tag}`).toBe(true);
    }
  }
};

const open = async (bytes: Buffer) => {
  const parser = new DocxParser(bytes);
  await parser.getAST();
  return parser.getDocumentDom();
};

describe('elementsNamed', () => {
  it('answers as the library does, on every test file that opens', async () => {
    let compared = 0;
    for (const file of walk(FIXTURES)) {
      let dom: Document;
      try {
        dom = await open(fs.readFileSync(file));
      } catch {
        continue; // encrypted and broken fixtures
      }
      for (const root of rootsOf(dom)) sameAsLibrary(root, path.relative(FIXTURES, file));
      compared++;
    }
    expect(compared).toBeGreaterThan(80);
  }, 300000);

  const paragraph = (dom: Document) => {
    const p = dom.createElement('w:p');
    p.appendChild(dom.createElement('w:r')).appendChild(dom.createElement('w:t'));
    return p;
  };
  const CHANGES: Array<[string, (dom: Document, body: Element) => void]> = [
    ['append', (dom, body) => void body.appendChild(paragraph(dom))],
    ['insert before', (dom, body) => void body.insertBefore(paragraph(dom), body.firstChild)],
    ['remove', (_dom, body) => void body.removeChild(body.firstChild!)],
    ['remove deep', (_dom, body) => { const t = body.getElementsByTagName('w:t')[0]; t.parentNode!.removeChild(t); }],
    ['replace', (dom, body) => void body.replaceChild(dom.createElement('w:tbl'), body.firstChild!)],
    ['move', (_dom, body) => void body.appendChild(body.firstChild!)],
    ['fragment', (dom, body) => { const f = dom.createDocumentFragment(); f.appendChild(paragraph(dom)); f.appendChild(paragraph(dom)); body.appendChild(f); }],
    ['text content', (_dom, body) => { (body.getElementsByTagName('w:p')[0] as Element).textContent = 'gone'; }],
    ['imported', (dom, body) => void body.appendChild(dom.importNode(paragraph(dom), true))],
    ['made by another document', (dom, body) => { const other = new DOMParser().parseFromString('<x/>', 'text/xml') as unknown as Document; body.appendChild(paragraph(other)); body.lastChild!.firstChild!.appendChild(other.createElement('w:t')); }],
  ];

  it.each(CHANGES)('answers for the tree as it is after: %s', async (_label, change) => {
    const bytes = fs.readFileSync(path.join(FIXTURES, 'minimal-two-paragraph.docx'));
    for (const copied of [false, true]) {
      const opened = await open(bytes);
      const dom = copied ? (opened.cloneNode(true) as Document) : opened;
      const roots = rootsOf(dom);
      for (const root of roots) sameAsLibrary(root, 'before');
      change(dom, dom.getElementsByTagName('w:body')[0]);
      for (const root of roots) sameAsLibrary(root, copied ? 'after, on a copy' : 'after');
    }
  });

  it('answers for the tree as it is after a change made on a copied document itself', async () => {
    // xmldom counts such a change on the document that was copied, not on the copy.
    const copy = (await open(fs.readFileSync(path.join(FIXTURES, 'minimal-two-paragraph.docx')))).cloneNode(true) as Document;
    sameAsLibrary(copy, 'before');
    copy.removeChild(copy.documentElement);
    sameAsLibrary(copy, 'after');
  });

  it('gives a list that a later change does not alter', async () => {
    const dom = await open(fs.readFileSync(path.join(FIXTURES, 'minimal-two-paragraph.docx')));
    const found = elementsNamed(dom, 'w:p');
    const count = found.length;
    for (const p of found) p.parentNode!.removeChild(p);
    expect(found).toHaveLength(count);
    expect(elementsNamed(dom, 'w:p')).toHaveLength(0);
    found.push(dom.documentElement);
    expect(elementsNamed(dom, 'w:p')).toHaveLength(0);
  });
});
