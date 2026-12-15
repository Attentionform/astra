/**
 * A section break copies the references of the section it splits, and files made by other programs often point several sections at one header part.
 * Removing the header of one section must leave the part, and the other sections' references, alone (this held before the cover work; the test keeps it so).
 */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, composeDocument, validateDocxBuffer } from '../../packages/engine/src';

describe('removing the header of one section when another section uses the same part', () => {
  it('keeps the part and the other section\'s reference', async () => {
    const parser = DocxParser.createNewDocument('blank');
    await composeDocument(parser, '# One\n\nFirst.\n\n# Two\n\nSecond.\n', { anchor: 'end' } as never);
    const first = new OperationEngine(await parser.getAST(), parser);
    expect((await first.executeBatch({ operations: [{ action: 'headerFooter', operation: 'set', targetType: 'header', sectionIndex: 1, text: 'SHARED HEADER' }] } as never)).success).toBe(true);
    const split = new OperationEngine(await parser.getAST(), parser);
    const heading = (await parser.getAST()).sections[0].nodes.find((n) => /Two/.test((n.xml as Element).textContent ?? ''))!;
    expect((await split.executeBatch({ operations: [{ action: 'insert', type: 'sectionBreak', anchor: heading.id, position: 'before', breakType: 'nextPage' }] } as never)).success).toBe(true);

    // Point the second section at the very part the first one uses (what a file from another program does).
    const sectPrs = parser.getSectPrElements();
    expect(sectPrs.length).toBe(2);
    const ref = sectPrs[0].getElementsByTagName('w:headerReference')[0];
    expect(ref, 'the first section has a header').toBeTruthy();
    const rId = ref.getAttribute('r:id')!;
    if (!sectPrs[1].getElementsByTagName('w:headerReference')[0]) {
      const copy = ref.cloneNode(true) as Element;
      sectPrs[1].insertBefore(copy, sectPrs[1].firstChild);
    }

    const remove = new OperationEngine(await parser.getAST(), parser);
    const result = await remove.executeBatch({ operations: [{ action: 'headerFooter', operation: 'remove', targetType: 'header', sectionIndex: 1 }] } as never);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);

    const zip = new AdmZip(parser.rezip());
    const xml = zip.readAsText('word/document.xml');
    const sections = [...xml.matchAll(/<w:sectPr[^>]*>[^]*?<\/w:sectPr>/g)].map((m) => m[0]);
    expect(sections[0]).not.toContain('headerReference');
    expect(sections[1]).toContain(`r:id="${rId}"`);
    expect(zip.getEntries().some((e) => /^word\/header\d*\.xml$/.test(e.entryName) && zip.readAsText(e.entryName).includes('SHARED HEADER'))).toBe(true);
    expect((await validateDocxBuffer(parser.rezip())).ok).toBe(true);
  });
});
