/**
 * Which section an operation changes, when the caller names it by a block of that section.
 *
 * `target` of a section operation is a section id or the id of any block (a paragraph, a table, a table cell address)
 * in the section. `sectionIndex` counts sections from 1. When both are given they must name the same section.
 */
import type { DocumentAST } from '../ast';
import { toError } from '../errors';
import { findNode } from './base';

const previewOf = (ast: DocumentAST, index: number): string => {
  const first = ast.sections[index]?.nodes.find((n) => ((n.xml as Element | undefined)?.textContent ?? '').trim() !== '');
  const text = ((first?.xml as Element | undefined)?.textContent ?? '').replace(/\s+/g, ' ').trim();
  return text ? `"${text.slice(0, 40)}${text.length > 40 ? '…' : ''}"` : 'no text';
};

/** One line per section, for a message that asks the caller to choose. */
export function describeSections(ast: DocumentAST): string {
  return ast.sections.map((_, i) => `${i + 1}: starts with ${previewOf(ast, i)}`).join('; ');
}

/**
 * The 0-based index of the section a `target` names, or undefined when there is no target. `sectionIndex0` is the index
 * from `sectionIndex` when one was given.
 */
export function sectionIndexOfTarget(ast: DocumentAST, opName: string, target: unknown, sectionIndex0?: number): number | undefined {
  if (target === undefined || target === null || target === '') return sectionIndex0;
  if (typeof target !== 'string') {
    throw toError('E_VALIDATION', `${opName} target must be a section id or the id of a block in the section`, 'pass the id of a paragraph that is in the section, as inspect_document lists it');
  }
  let index = ast.sections.findIndex((s) => s.id === target);
  if (index === -1) {
    const node = findNode(ast, target);
    const hostId = node?.id ?? target;
    index = node ? ast.sections.findIndex((s) => s.nodes.some((n) => n.id === hostId)) : -1;
  }
  if (index === -1) {
    throw toError(
      'E_VALIDATION',
      `Target section not found: '${target}' is neither a section id nor the id of a block in the document`,
      `pass the id of a paragraph in the section (inspect_document lists them), or sectionIndex 1 to ${ast.sections.length}. Sections: ${describeSections(ast)}`
    );
  }
  if (sectionIndex0 !== undefined && sectionIndex0 !== index) {
    throw toError(
      'E_VALIDATION',
      `${opName}: target '${target}' is in section ${index + 1}, but sectionIndex is ${sectionIndex0 + 1}`,
      'pass target or sectionIndex, not two that name different sections'
    );
  }
  return index;
}
