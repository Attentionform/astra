/**
 * Names that an earlier version took, and what replaces each. The schemas use them, so that the refusal of one names its replacement in every
 * way in (MCP, agent toolkit, worker, command line). They are refused, never ignored.
 */
export const REPLACED_PAGE_SETUP_FIELDS: Readonly<Record<string, string>> = {
  marginTop: 'margins.top',
  marginBottom: 'margins.bottom',
  marginLeft: 'margins.left',
  marginRight: 'margins.right',
  headerDistance: 'margins.header',
  footerDistance: 'margins.footer',
  header: 'margins.header',
  footer: 'margins.footer',
  margin: 'margins',
  pageSize: 'paperSize (a paper name, a size such as "148x210mm", or { width, height })',
};

export const REPLACED_NEW_DOCUMENT_FIELDS: Readonly<Record<string, string>> = {
  pageSize: 'page.size',
  marginTop: 'page.margins.top',
  marginBottom: 'page.margins.bottom',
  marginLeft: 'page.margins.left',
  marginRight: 'page.margins.right',
  margins: 'page.margins',
  orientation: 'page.orientation',
};

/** An error map for a strict object: the message of an unknown key that was replaced says by what. Every other issue keeps its own message. */
export const namingReplacements =
  (replaced: Readonly<Record<string, string>>) =>
  (issue: { code?: string; keys?: readonly string[] }): string | undefined => {
    if (issue.code !== 'unrecognized_keys' || !issue.keys?.some((key) => Object.hasOwn(replaced, key))) return undefined;
    return issue.keys.map((key) => (Object.hasOwn(replaced, key) ? `"${key}" is no longer a field; use ${replaced[key]}` : `Unrecognized key: "${key}"`)).join('; ');
  };
