/**
 * An insert after a block stays in the section of that block (W1). "After X" means right after X and after what was already inserted there, never past a
 * section break that was put behind it, and never past a break that the paragraph X itself carries.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser } from '../../packages/engine/src/parser';
import { OperationEngine } from '../../packages/engine/src/operation-engine';

type Op = Record<string, unknown>;

async function session(setup: Op[] = []) {
  const parser = DocxParser.createNewDocument('blank');
  const engine = new OperationEngine(await parser.getAST(), parser);
  const run = async (...operations: Op[]) => {
    const result = await engine.executeBatch({ operations } as never);
    expect(result.errors).toEqual([]);
    return result;
  };
  if (setup.length > 0) await run(...setup);
  return { parser, engine, run };
}

/** The body as words: each paragraph or table by its text, and `|` where a section ends. */
function outline(parser: DocxParser): string {
  const xml = new AdmZip(parser.rezip()).readAsText('word/document.xml');
  const body = /<w:body>(.*)<\/w:body>/s.exec(xml)![1];
  return (body.match(/<w:tbl>.*?<\/w:tbl>|<w:p(?: [^>]*)?\/>|<w:p[ >].*?<\/w:p>/gs) ?? [])
    .map((block) => {
      const text = [...block.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('');
      return `${block.startsWith('<w:tbl') ? `[${text}]` : text}${block.includes('<w:sectPr') ? '|' : ''}`;
    })
    .filter((part) => part !== '')
    .join(' ');
}

const para = (text: string, id: string): Op => ({ action: 'insert', type: 'paragraph', anchor: 'end', text, id });
const brk: Op = { action: 'insert', type: 'sectionBreak', anchor: 'end', breakType: 'nextPage' };
const after = (anchor: string, text: string, extra: Op = {}): Op => ({ action: 'insert', type: 'paragraph', anchor, position: 'after', text, ...extra });

describe('insert after the last block of a section', () => {
  it('after a paragraph that a section break was put behind', async () => {
    const { parser, run } = await session([para('one', 'a'), brk]);
    await run(after('a', 'ADDED'));
    expect(outline(parser)).toBe('one ADDED |');
  });

  it('after a table that a section break was put behind', async () => {
    const { parser, run } = await session([{ action: 'insert', type: 'table', anchor: 'end', rows: [['cell']] }, brk]);
    const table = (await parser.getAST()).sections[0].nodes.find((n) => n.type === 'table')!;
    await run(after(table.id, 'ADDED'));
    expect(outline(parser)).toBe('[cell] ADDED |');
  });

  it('two inserts after the same block keep their order, also before a section break', async () => {
    const { parser, run } = await session([para('one', 'a'), brk]);
    await run(after('a', 'first'), after('a', 'second'));
    await run(after('a', 'third'));
    expect(outline(parser)).toBe('one first second third |');
  });

  it('an insert after a block does not follow an earlier insert that was moved away', async () => {
    const { parser, run } = await session([para('one', 'a'), para('two', 'b')]);
    await run(after('a', 'moved', { id: 'm' }));
    await run({ action: 'move', target: 'm', anchor: 'b', position: 'after' });
    await run(after('a', 'ADDED'));
    expect(outline(parser)).toBe('one ADDED two moved');
  });

  it('a list of operations is not changed by running it, and runs again', async () => {
    const operations = [{ action: 'insert', type: 'paragraph', anchor: 'end', text: 'again' }];
    const written = JSON.parse(JSON.stringify(operations));
    const { parser, run } = await session([para('one', 'a')]);
    await run(...operations);
    expect(operations).toEqual(written);
    const second = await session([para('two', 'b')]);
    await second.run(...operations);
    await run(...operations);
    expect(outline(parser)).toBe('one again again');
    expect(outline(second.parser)).toBe('two again');
  });

  /** A file written by Word often keeps the break in the last paragraph of the section, with its text. */
  async function breakInText() {
    const s = await session([para('one', 'a'), brk, para('next', 'n')]);
    const bytes = new AdmZip(s.parser.rezip());
    let xml = bytes.readAsText('word/document.xml');
    const sectPr = /<w:sectPr>.*?<\/w:sectPr>/s.exec(xml)![0];
    xml = xml.replace(/<w:p [^>]*><w:pPr><w:sectPr>.*?<\/w:sectPr><\/w:pPr><\/w:p>/s, '');
    xml = xml.replace(/(<w:p [^>]*>)(<w:r><w:t>one<\/w:t>)/, `$1<w:pPr>${sectPr}</w:pPr>$2`);
    bytes.updateFile('word/document.xml', Buffer.from(xml));
    const parser = new DocxParser(bytes.toBuffer());
    const engine = new OperationEngine(await parser.getAST(), parser);
    const one = (await parser.getAST()).sections[0].nodes.find((n) => n.metadata.text === 'one')!;
    return { parser, engine, one };
  }

  it('after a text paragraph that carries the break itself', async () => {
    const { parser, engine, one } = await breakInText();
    expect(outline(parser)).toBe('one| next');
    const result = await engine.executeBatch({ operations: [after(one.id, 'ADDED')] } as never);
    expect(result.errors).toEqual([]);
    expect(outline(parser)).toBe('one ADDED | next');
    expect((await parser.getAST()).sections[0].nodes.map((n) => n.metadata.text)).toContain('ADDED');
  });

  it('a table after such a paragraph gets a paragraph that carries the break', async () => {
    const { parser, engine, one } = await breakInText();
    await engine.executeBatch({ operations: [{ action: 'insert', type: 'table', anchor: one.id, position: 'after', rows: [['cell']] }] } as never);
    expect(outline(parser)).toBe('one [cell] | next');
  });

  it('rejecting a tracked insert after such a paragraph keeps the section break', async () => {
    const { parser, engine, one } = await breakInText();
    await engine.executeBatch({ operations: [after(one.id, 'ADDED', { trackChanges: true })] } as never);
    const rejected = await engine.executeBatch({ operations: [{ action: 'trackedChange', operation: 'rejectAll' }] } as never);
    expect(rejected.errors).toEqual([]);
    expect(outline(parser)).toBe('one | next');
  });

  it('after an empty break paragraph, the insert is the start of the next section', async () => {
    const { parser, run } = await session([para('one', 'a'), brk]);
    const breakNode = (await parser.getAST()).sections[0].nodes.at(-1)!;
    await run(after(breakNode.id, 'second section'));
    expect(outline(parser)).toBe('one | second section');
  });
});
