/**
 * The colour pairs of a style guide that have to be readable, and the findings when one is not. The same findings are the notes that
 * `parseStyleGuide` returns for the table header and the `guide-contrast` rule of the linter. A finding names both colours, the ratio and,
 * where the engine picks another colour, the colour used.
 */
import type { StyleGuideConfig } from './types';
import { contrastRatio, headerTextChoice, TABLE_CONTRAST_MIN_RATIO } from '../operations/table';

const hexOf = (value: string | undefined): string | undefined => {
  const v = value?.replace(/^#/, '').toUpperCase();
  return v && /^[0-9A-F]{6}$/.test(v) ? v : undefined;
};

const ratio = (a: string, b: string): string => contrastRatio(a, b).toFixed(1);

/**
 * The note for a table header whose text colour does not read on its fill, or null. It names both colours, the ratio and the colour used.
 * Only a `Header Text` that the guide sets gets a note: a text colour that the guide never named is chosen without a word.
 */
export function tableHeaderPairNote(guide: StyleGuideConfig): string | null {
  if (!guide.explicit?.includes('tables.headertext')) return null;
  const fill = hexOf(guide.tables.headerFill);
  const text = hexOf(guide.tables.headerText);
  if (!fill || !text || contrastRatio(text, fill) >= TABLE_CONTRAST_MIN_RATIO) return null;
  const used = headerTextChoice(fill, text).text ?? '000000';
  return `Header Text #${text} has a contrast of ${ratio(text, fill)}:1 on Header Fill #${fill}, below ${TABLE_CONTRAST_MIN_RATIO}:1; table headers use #${used} (${ratio(used, fill)}:1)`;
}

/** Every pair of the guide that does not read: the header, and the colours the guide sets for text on white. */
export function guideContrastFindings(guide: StyleGuideConfig): string[] {
  const out: string[] = [];
  const header = tableHeaderPairNote(guide);
  if (header) out.push(header);
  const onWhite: Array<[string, string | undefined]> = [
    ['Heading 1', guide.typography.heading1?.color],
    ['Heading 2', guide.typography.heading2?.color],
    ['Heading 3', guide.typography.heading3?.color],
    ['Title', guide.typography.title?.color],
    ['Link', guide.palette.link],
    ['Primary', guide.explicit?.includes('palette.primary') ? guide.palette.primary : undefined],
    ['Secondary', guide.explicit?.includes('palette.secondary') ? guide.palette.secondary : undefined],
    ['Neutral Dark', guide.explicit?.includes('palette.neutraldark') ? guide.palette.neutralDark : undefined],
  ];
  for (const [name, value] of onWhite) {
    const hex = hexOf(value);
    if (hex && contrastRatio(hex, 'FFFFFF') < TABLE_CONTRAST_MIN_RATIO) {
      out.push(`${name} #${hex} has a contrast of ${ratio(hex, 'FFFFFF')}:1 on white, below ${TABLE_CONTRAST_MIN_RATIO}:1; choose a darker colour`);
    }
  }
  return out;
}
