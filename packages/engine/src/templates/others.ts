import { DESIGN, DESIGN_VERSION, themed, type TemplateLook } from './themes';
import { LETTER, buildPackage, p, type PageSetup } from './lib';

const D = DESIGN;

/** A blank document: the design system's styles and page setup, one empty paragraph, nothing visible. */
export function blank(page: PageSetup = LETTER, look?: TemplateLook): Buffer {
  return buildPackage({ theme: themed(D, look), template: 'blank', designVersion: DESIGN_VERSION, body: p('', { style: 'Normal' }), page });
}
