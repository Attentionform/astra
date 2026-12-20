import { describe, it, expect } from 'vitest';
import * as fs from 'fs';
import * as path from 'path';
import AdmZip from 'adm-zip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { copyDocument } from '../../packages/engine/src/ooxml/copy-document';
import { elementsNamed } from '../../packages/engine/src/ooxml/elements-named';

/** Every node of a tree as the XML library reports it. */
function shape(node: Node, owner: Node, out: unknown[] = []): unknown[] {
  for (let child = node.firstChild; child; child = child.nextSibling) {
    const el = child as Element;
    expect(child.ownerDocument).toBe(owner);
    out.push([
      child.nodeType, child.nodeName, el.prefix ?? null, el.localName ?? null, el.namespaceURI ?? null, child.nodeValue ?? null,
      el.attributes ? Array.from(el.attributes).map((a) => [a.name, a.prefix ?? null, a.localName ?? null, a.namespaceURI ?? null, a.value]) : null,
    ]);
    shape(child, owner, out);
    out.push('/');
  }
  return out;
}

const fixtures = path.join(__dirname, '..', 'fixtures');
const files = (fs.readdirSync(fixtures, { recursive: true }) as string[]).filter((f) => f.endsWith('.docx')).slice(0, 60);

describe('copyDocument', () => {
  it('copies every XML part of the fixtures node for node', () => {
    let parts = 0;
    for (const file of files) {
      let entries: AdmZip.IZipEntry[];
      try {
        entries = new AdmZip(path.join(fixtures, file)).getEntries();
      } catch {
        continue;
      }
      for (const entry of entries) {
        if (!/\.(xml|rels)$/.test(entry.entryName)) continue;
        let doc: Document;
        try {
          doc = new DOMParser({ onError: () => undefined } as never).parseFromString(entry.getData().toString('utf8'), 'text/xml') as unknown as Document;
        } catch {
          continue;
        }
        if (!doc.documentElement) continue;
        const copy = copyDocument(doc);
        const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
        expect(serialize(copy)).toBe(serialize(doc));
        expect(shape(copy, copy)).toEqual(shape(doc, doc));
        parts++;
      }
    }
    expect(parts).toBeGreaterThan(100);
  });

  it('lists the elements of the copy afresh after the copy changes, and leaves the source alone', () => {
    const source = new DOMParser().parseFromString('<w:body xmlns:w="urn:w"><w:p/></w:body>', 'text/xml') as unknown as Document;
    const copy = copyDocument(source);
    for (let i = 0; i < 3; i++) expect(elementsNamed(copy, 'w:p')).toHaveLength(1);
    copy.documentElement.appendChild(copy.createElementNS('urn:w', 'w:p'));
    expect(elementsNamed(copy, 'w:p')).toHaveLength(2);
    expect(elementsNamed(source, 'w:p')).toHaveLength(1);
  });
});
