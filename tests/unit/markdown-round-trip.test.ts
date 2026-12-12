/** Markdown that compose reads comes back out of the Markdown export: list levels and numbers, task boxes, the inline tags (U6). */
import { describe, it, expect } from 'vitest';
import { DocxParser } from '../../packages/engine/src/parser';
import { composeDocument } from '../../packages/engine/src/compose/markdown';
import { convertAstToMarkdown } from '../../packages/engine/src/export/markdown';

async function roundTrip(markdown: string): Promise<string> {
  const parser = DocxParser.createNewDocument('blank');
  const result = await composeDocument(parser, markdown);
  expect(result.errors).toEqual([]);
  const loaded = new DocxParser(parser.rezip());
  return (await convertAstToMarkdown(await loaded.getAST())).replace(/^---\n[\s\S]*?\n---\n/, '').trim();
}

describe('Markdown round trip', () => {
  it('keeps list levels, numbers and task boxes', async () => {
    const source = '- a\n    - b\n        1. c\n- [x] done\n    - [ ] open\n- d\n\nbetween\n\n4. four\n5. five';
    const out = await roundTrip(source);
    expect(out).toContain('- a\n    - b\n        1. c\n');
    expect(out).toContain('- [x] done\n    - [ ] open\n- d');
    expect(out).toContain('4. four\n5. five');
    expect(await roundTrip(out)).toBe(out);
  });

  it('keeps the numbers of a list that a paragraph interrupts, and a paragraph under an item', async () => {
    const out = await roundTrip('1. one\n\n    more\n\n2. two\n\ntext\n\n3. three\n');
    expect(out).toContain('1. one\n\n    more\n');
    expect(out).toContain('2. two');
    expect(out).toContain('3. three');
    expect(await roundTrip(out)).toBe(out);
  });

  it('keeps sub, sup, underline and line breaks', async () => {
    const out = await roundTrip('## H<sub>2</sub>O<br>x<sup>2</sup>\n\na <u>b **c**</u><br>d\n\n- e<br>f\n');
    expect(out).toContain('## H<sub>2</sub>O<br>x<sup>2</sup>');
    expect(out).toContain('a <u>b **c**</u><br>d');
    expect(out).toContain('- e<br>f');
    expect(await roundTrip(out)).toBe(out);
  });

  it('keeps a code block under its item, and the marks inside a callout', async () => {
    const out = await roundTrip('1. run\n\n    ```bash\n    npm test\n    ```\n\n2. ship\n\n> [!WARNING]\n> Do <u>not</u> **publish** on H<sub>2</sub>O day.\n');
    expect(out).toContain('1. run\n\n    ```bash\n    npm test\n    ```');
    expect(out).toContain('> Do <u>not</u> **publish** on H<sub>2</sub>O day.');
    expect(await roundTrip(out)).toBe(out);
  });
});
