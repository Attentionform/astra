// Compiling Markdown takes a time that grows with the text: the line of each block is found in one pass, and the
// search for the next formula stops where the paragraph does.
import { describe, expect, it } from 'vitest';
import { compileMarkdown } from '@attentionform/astra-engine';

const paragraphs = (n: number) => Array.from({ length: n }, (_, i) => `Paragraph ${i} has a handful of ordinary words.`).join('\n\n');
const fastest = (md: string) => Math.min(...[1, 2, 3].map(() => {
  const start = performance.now();
  compileMarkdown(md);
  return performance.now() - start;
}));

describe('a long Markdown text', () => {
  it('reads the same before a formula that comes later', () => {
    // A line that only looks like the start of a table ends a paragraph. A formula further down used to glue the two.
    const start = '**bold $$** tail\n\\(z\\)\n|---|---|';
    const alone = compileMarkdown(start);
    expect(alone).toHaveLength(2);
    expect(compileMarkdown(`${start}\n\n$$ q $$\n`).slice(0, 2)).toEqual(alone);
  });

  it('is still found after a line that holds only a tab, inside one paragraph', () => {
    const types = compileMarkdown('text\n\t\n$$ q $$\n').map((op) => (op as { type?: string; action: string }).type ?? op.action);
    expect(types).toEqual(['paragraph', 'equation']);
  });

  it('are exact far into the text', () => {
    expect(() => compileMarkdown(`${paragraphs(5000)}\n\n![x](http://example.com/a.png)\n`)).toThrow(/line 10001\b/);
  });

  it('cost a time that grows with the text, not with its square', () => {
    const small = fastest(paragraphs(2500));
    const large = fastest(paragraphs(20000));
    // Eight times the text. Counting from the start for each block takes about 64 times as long.
    expect(large / small).toBeLessThan(24);
  }, 120000);
});
