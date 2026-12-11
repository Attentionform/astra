/**
 * The colour of a link that the engine writes into a run. A document that has a `Hyperlink` character style with a colour (every built-in
 * template has one, and a style guide gives it the Primary colour; a document from Word has one once it holds a link) sets the colour of its
 * links; any other document gets the usual blue.
 */
export const DEFAULT_LINK_COLOUR = '0066CC';

/** The colour of the `Hyperlink` style in the styles part, or the usual blue when there is no such style or the style has no colour. */
export function linkColourOf(parser: { getStylesDom(): Document | null } | undefined): string {
  const styles = parser?.getStylesDom();
  if (!styles) return DEFAULT_LINK_COLOUR;
  for (const style of Array.from(styles.getElementsByTagName('w:style'))) {
    if (style.getAttribute('w:styleId') !== 'Hyperlink') continue;
    const val = style.getElementsByTagName('w:color')[0]?.getAttribute('w:val') ?? '';
    return /^[0-9A-Fa-f]{6}$/.test(val) ? val.toUpperCase() : DEFAULT_LINK_COLOUR;
  }
  return DEFAULT_LINK_COLOUR;
}
