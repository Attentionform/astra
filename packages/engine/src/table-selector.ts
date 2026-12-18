/**
 * `table:N` names the Nth table of the body where an id is asked for, as `table:2`, `table:2:r1c3` or `table:2:r1`. It is for people: it is resolved when a call runs,
 * against the document as it is then, and is never stored or returned. A table inside a table, or in a header, footer or note, has no number.
 */
import type { DocumentAST, Node } from './ast';
import { visibleText } from './ooxml/paragraph-text';
import { isEquationTable } from './operations/equation-table';

const SELECTOR = /^table:([1-9]\d*)(:r\d+c\d+(?::p\d+)?|:r\d+c\d+-r\d+c\d+|:r\d+|:c\d+)?$/;

/** The fields of an operation that hold the id of a node. */
const ID_FIELDS = ['target', 'anchor', 'tableId', 'previousNodeId'] as const;

/** The tables that have a number, in reading order: `inspect` shows the number of each. */
export function numberedTables(ast: DocumentAST): Node[] {
  // A numbered equation is a table only in the file.
  return ast.sections.flatMap((s) => s.nodes).filter((n) => n.type === 'table' && (n.xml as Element | undefined)?.tagName === 'w:tbl' && !isEquationTable(n.xml as Element));
}

/** `Table 2 (t_001) "Item | Owner"`: the number, the id and the first row. */
function describeTable(table: Node, number: number): string {
  const row = (table.xml as Element).getElementsByTagName('w:tr')[0];
  const cells = row ? Array.from(row.getElementsByTagName('w:tc'), (tc) => Array.from(tc.getElementsByTagName('w:p'), (p) => visibleText(p)).join(' ').trim()) : [];
  const first = cells.join(' | ');
  return `Table ${number} (${table.id}) "${first.length > 40 ? `${first.slice(0, 39)}…` : first}"`;
}

/** The id that `table:N` stands for, or the value as it is when it is anything else. */
export function resolveTableSelector(ast: DocumentAST, value: string): string {
  const match = SELECTOR.exec(value);
  if (!match) return value;
  const tables = numberedTables(ast);
  const table = tables[Number(match[1]) - 1];
  if (!table) {
    const shown = tables.slice(0, 10).map((t, i) => describeTable(t, i + 1)).join(', ');
    const there = tables.length === 0 ? 'the document has no tables' : `the document has ${tables.length} table${tables.length === 1 ? '' : 's'}: ${shown}${tables.length > 10 ? ', …' : ''}`;
    throw Object.assign(new Error(`E_VALIDATION: there is no ${value}: ${there}. Remedy: pass the number or the id of one of them. A table made in the same batch has no number yet: give its insert an id and use that id (for a cell, <id>:r1c1).`), {
      code: 'E_VALIDATION',
      retryable: false,
      remedy: 'pass the number or the id of one of the tables',
    });
  }
  return `${table.id}${match[2] ?? ''}`;
}

/** A copy of an operation with every `table:N` in an id field, or in `params`, resolved. An operation without one is returned as it is. */
export function resolveTableSelectors<T>(ast: DocumentAST, operation: T): T {
  if (operation === null || typeof operation !== 'object') return operation;
  const record = operation as Record<string, unknown>;
  let copy: Record<string, unknown> | null = null;
  for (const field of ID_FIELDS) {
    const value = record[field];
    if (typeof value !== 'string' || !SELECTOR.test(value)) continue;
    copy ??= { ...record };
    copy[field] = resolveTableSelector(ast, value);
  }
  const params = record['params'];
  if (params !== null && typeof params === 'object') {
    const resolved = resolveTableSelectors(ast, params);
    if (resolved !== params) (copy ??= { ...record })['params'] = resolved;
  }
  return (copy ?? operation) as T;
}
