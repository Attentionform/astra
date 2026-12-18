/**
 * The colour of a link that the engine writes into a run. A document that has a `Hyperlink` character style with a colour (every built-in
 * template has one, and a style guide gives it the Primary colour; a document from Word has one once it holds a link) sets the colour of its
 * links; any other document gets the usual blue. In the same way a `Hyperlink` style that says no underline gives links without one.
 */
export const DEFAULT_LINK_COLOUR = '0066CC';

function hyperlinkStyle(parser: { getStylesDom(): Document | null } | undefined): Element | undefined {
  const styles = parser?.getStylesDom();
  if (!styles) return undefined;
  return Array.from(styles.getElementsByTagName('w:style')).find((style) => style.getAttribute('w:styleId') === 'Hyperlink');
}

/** The colour of the `Hyperlink` style in the styles part, or the usual blue when there is no such style or the style has no colour. */
export function linkColourOf(parser: { getStylesDom(): Document | null } | undefined): string {
  const val = hyperlinkStyle(parser)?.getElementsByTagName('w:color')[0]?.getAttribute('w:val') ?? '';
  return /^[0-9A-Fa-f]{6}$/.test(val) ? val.toUpperCase() : DEFAULT_LINK_COLOUR;
}

/** The underline of a link: none when the `Hyperlink` style says so, else a single line. */
export function linkUnderlineOf(parser: { getStylesDom(): Document | null } | undefined): 'single' | 'none' {
  return hyperlinkStyle(parser)?.getElementsByTagName('w:u')[0]?.getAttribute('w:val') === 'none' ? 'none' : 'single';
}
