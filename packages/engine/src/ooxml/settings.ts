/**
 * Reading the switches of word/settings.xml, which hold for the whole document. `operations/settings-part.ts` writes them.
 */
export const SETTINGS_PART = 'word/settings.xml';

/** True when the settings part switches `tag` on (the element is present and not `w:val="0"`, `false` or `off`). */
export function settingsFlag(settingsXml: string | null, tag: string): boolean {
  if (settingsXml === null) return false;
  const m = new RegExp(`<${tag}(\\s[^>]*)?/?>`).exec(settingsXml);
  if (!m) return false;
  return !/w:val="(0|false|off)"/.test(m[1] ?? '');
}
