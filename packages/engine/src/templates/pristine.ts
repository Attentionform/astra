import AdmZip from '../adm-zip-safe';
import { DOMParser } from '../ooxml/dom-parser';
import { findRegion, findSlot, hashNodes } from '../compose/template-canonical';
import { buildTemplate } from './index';
import type { PageSetup } from './lib';
import type { TemplateLook } from './themes';

/** The hashes of the placeholder body and the title slot that a template has when it is new on a page. */
export interface PristineHashes {
  region: string;
  slots: Record<string, string>;
}

/** The hashes of the placeholder body and the title slots of a main document part; null when it has no placeholder body. */
function hashesOfDocument(xml: string): PristineHashes | null {
  const body = new DOMParser().parseFromString(xml, 'text/xml').getElementsByTagName('w:body')[0];
  const region = body ? findRegion(body) : null;
  if (!region || region.nodes.length === 0) return null;
  const slots: Record<string, string> = {};
  const title = findSlot(body, 'title');
  if (title) slots.title = hashNodes(title.nodes);
  const subtitle = findSlot(body, 'subtitle');
  if (subtitle) slots.subtitle = hashNodes(subtitle.nodes);
  return { region: hashNodes(region.nodes), slots };
}

/**
 * A style guide changes how the body of a new document looks, so the body no longer matches the stock one. The look is written after the
 * template name (`name@version:look=<base64url>`), and compose builds the template with it again to know the body as it was made. The
 * document is never believed about its own body: it can only name a look, and the engine computes what that look gives.
 */
export function stampMadeLook(zip: AdmZip, look: TemplateLook | undefined): void {
  if (!look || !zip.getEntry('docProps/custom.xml')) return;
  const custom = zip.readAsText('docProps/custom.xml');
  // The logo goes to the cover and the header, not into the sample body, and it is too large for a property.
  const drawn = Object.fromEntries(Object.entries(look).filter(([key]) => key !== 'logo' && key !== 'logoInHeader'));
  const value = Buffer.from(JSON.stringify(drawn), 'utf8').toString('base64url');
  const stamped = custom.replace(/(\bname="AstraTemplate"[^>]*>\s*<vt:lpwstr>[a-z0-9-]+@\d+)(<\/vt:lpwstr>)/, (_all, before: string, after: string) => `${before}:look=${value}${after}`);
  zip.updateFile('docProps/custom.xml', Buffer.from(stamped, 'utf8'));
}

const SIZE = (v: unknown): boolean => typeof v === 'number' && Number.isFinite(v) && v > 0 && v <= 2000;
/** A font name or another short word that may go into an XML attribute. */
const WORD = (v: unknown): boolean => typeof v === 'string' && /^[^<>&"\p{Cc}]{1,64}$/u.test(v);
const COLOR = (v: unknown): boolean => typeof v === 'string' && /^[0-9A-Fa-f]{6}$/.test(v);
const RECORD = (v: unknown, each: (value: unknown) => boolean): boolean => typeof v === 'object' && v !== null && !Array.isArray(v) && Object.values(v).every(each);

const LOOK_KEYS: Record<Exclude<keyof TemplateLook, 'logo' | 'logoInHeader'>, (v: unknown) => boolean> = {
  bodyFont: WORD,
  headingFont: WORD,
  codeFont: WORD,
  titleFont: WORD,
  widowControl: (v) => typeof v === 'boolean',
  bodySize: SIZE,
  line: SIZE,
  colors: (v) => RECORD(v, COLOR),
  sizes: (v) => RECORD(v, SIZE),
  bold: (v) => typeof v === 'boolean' || RECORD(v, (b) => typeof b === 'boolean'),
};

/** The look a document names, when it is a look: the keys a guide can set, with values of their kind. Null for anything else. */
export function readMadeLook(encoded: string): TemplateLook | null {
  try {
    const look = JSON.parse(Buffer.from(encoded, 'base64url').toString('utf8')) as Record<string, unknown>;
    if (typeof look !== 'object' || look === null || Array.isArray(look)) return null;
    const known = Object.entries(look).every(([key, value]) => Object.hasOwn(LOOK_KEYS, key) && LOOK_KEYS[key as keyof typeof LOOK_KEYS](value));
    return known ? (look as TemplateLook) : null;
  } catch {
    return null;
  }
}

const cache = new Map<string, PristineHashes | null>();

/**
 * Builds a template for a page and measures it. The compose shortcut compares a document's body with this, so a document is recognised as
 * untouched whatever its paper and margins are: the body of a template follows its page, and the hash follows with it. Null for a template
 * with no placeholder body (blank). The result is a pure function of the arguments, so it is cached.
 */
export function pristineHashes(template: string, page: PageSetup, look?: TemplateLook): PristineHashes | null {
  const key = `${template}|${page.width}|${page.height}|${page.top}|${page.bottom}|${page.left}|${page.right}|${page.header}|${page.footer}|${page.gutter ?? 0}|${page.gutterAtTop ? 1 : 0}|${look ? JSON.stringify(look) : ''}`;
  const hit = cache.get(key);
  if (hit !== undefined) return hit;
  let result: PristineHashes | null;
  try {
    result = hashesOfDocument(new AdmZip(buildTemplate(template, page, look)).readAsText('word/document.xml'));
  } catch {
    result = null; // a look that no template can be drawn with
  }
  cache.set(key, result);
  return result;
}
