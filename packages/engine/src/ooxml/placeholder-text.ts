/**
 * Placeholder text. A built-in template writes a placeholder as a run in the `Placeholder` character
 * style; Word writes the text of a content control without a value in `PlaceholderText` and marks the control `w:showingPlcHdr`. This file reads
 * both forms.
 */

/** Character styles that mark placeholder text. */
export const PLACEHOLDER_STYLES: ReadonlySet<string> = new Set(['Placeholder', 'PlaceholderText']);

function childElement(parent: Element, tag: string): Element | null {
  for (let child = parent.firstChild; child; child = child.nextSibling) {
    if (child.nodeType === 1 && (child as Element).tagName === tag) return child as Element;
  }
  return null;
}

/** True when the run properties name a placeholder character style. */
export function hasPlaceholderStyle(properties: Element | null | undefined): boolean {
  const style = properties ? childElement(properties, 'w:rStyle') : null;
  return style !== null && PLACEHOLDER_STYLES.has(style.getAttribute('w:val') ?? '');
}

/** True when the content control shows its placeholder text instead of a value. */
export function showsPlaceholder(sdt: Element): boolean {
  const props = childElement(sdt, 'w:sdtPr');
  return props !== null && childElement(props, 'w:showingPlcHdr') !== null;
}
