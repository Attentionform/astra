/**
 * What a style guide has to say about a written document, in the shape that the tools and the SDKs give: the findings of the document, and the
 * notes on the guide file itself. Advice only: it never changes the exit code.
 */
import { chartXmlGetterForAst, DocxParser, lintDocumentStyle, type StyleGuideConfig } from '@attentionform/astra-engine/internal';
import { type GlobalOpts, print } from './output';

export interface StyleLine {
  nodeId: string;
  rule: string;
  message: string;
}

/** Prints a `STYLE` line for each finding and returns the findings followed by the notes on the guide. */
export async function styleReport(
  out: GlobalOpts,
  written: Buffer,
  guide: StyleGuideConfig | 'legacy' | undefined,
  notes: readonly string[] = [],
  macroOpts: ConstructorParameters<typeof DocxParser>[1] = {},
): Promise<StyleLine[]> {
  let findings: StyleLine[] = [];
  if (guide !== undefined && guide !== 'legacy') {
    try {
      const parser = new DocxParser(written, macroOpts);
      const ast = await parser.getAST();
      findings = lintDocumentStyle(ast, guide, chartXmlGetterForAst(ast, (part) => parser.getZipAdapter().readTextOrNull(part)));
    } catch {
      findings = []; // advice never fails a command that has written its file
    }
  }
  for (const w of findings) print(out, `STYLE ${w.rule} ${w.nodeId}: ${w.message.slice(0, 500)}`);
  return [...findings, ...notes.map((note) => ({ nodeId: '(guide)', rule: 'guide-parse', message: note.slice(0, 500) }))];
}
