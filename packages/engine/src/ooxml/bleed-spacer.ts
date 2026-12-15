/**
 * The header and footer that `pageSetup` `bleed` gives a cover: Word keeps room for an empty header line in every section, so the cover gets a part of one point.
 * A style guide leaves such a part alone.
 */
/** True for a header or footer that `bleed` made: one empty paragraph, one point high. It is not a header the author wrote, and a guide leaves it alone. */
export function isBleedSpacer(xml: string): boolean {
  return !/<w:t[ >]|<w:fldChar|<w:fldSimple|<w:drawing|<w:pict|<w:tbl[ >]/.test(xml) && /<w:spacing [^>]*w:line="20" w:lineRule="exact"/.test(xml);
}

/** A header or footer that holds one empty paragraph, one point high and with no border. */
export function bleedSpacerPart(targetType: 'header' | 'footer'): string {
  const root = targetType === 'header' ? 'w:hdr' : 'w:ftr';
  const style = targetType === 'header' ? 'Header' : 'Footer';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><${root} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:pPr><w:pStyle w:val="${style}"/><w:pBdr><w:top w:val="nil"/><w:bottom w:val="nil"/></w:pBdr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p></${root}>`;
}
