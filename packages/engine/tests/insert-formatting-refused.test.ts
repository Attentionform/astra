/**
 * Formatting on an insert is not applied, so it is refused and the style operation is named.
 */
import { describe, it, expect } from 'vitest';
import { DocxParser } from '../src/parser';
import { OperationEngine } from '../src/operation-engine';
import { validateOperationsStrict } from '../src/operation-schema';
import { operationIssueRemedy, type OperationIssue } from '../src/operation-hints';

const insert = (extra: Record<string, unknown>) => ({ action: 'insert', type: 'paragraph', anchor: 'end', text: 'words', ...extra });

function hint(extra: Record<string, unknown>): string {
  try {
    validateOperationsStrict([insert(extra)]);
  } catch (err) {
    return operationIssueRemedy([insert(extra)], (err as { issues: OperationIssue[] }).issues) ?? '';
  }
  throw new Error('accepted');
}

describe('formatting on an insert', () => {
  it.each([['fontFamily', 'fontFamily'], ['bold', 'bold'], ['font', 'fontFamily'], ['align', 'alignment']])('%s names the style operation', (key, meant) => {
    expect(hint({ [key]: 'x' })).toContain(`"action":"style","target":"<that id>","${meant}"`);
  });

  it('styleName names style', () => {
    expect(hint({ styleName: 'Heading 1' })).toContain('is "style"');
  });

  it('inside params is refused, not dropped', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const result = await new OperationEngine(await parser.getAST(), parser).executeBatch({ operations: [insert({ params: { fontFamily: 'Georgia', bold: true } })] as never });
    expect(result.success).toBe(false);
    expect(String(result.errors[0].error)).toContain('params.fontFamily, params.bold');
  });
});
