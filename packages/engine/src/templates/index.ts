/**
 * The built-in templates, built when a document is made. Each builder takes the page (size and margins, in twips) and writes a complete,
 * deterministic .docx: the same inputs give the same bytes. A template is therefore available at any valid page size, and the compose
 * shortcut can rebuild the pristine body for the page that a document has.
 */
import { blank } from './others';
import { report } from './recipes/report';
import { memo } from './recipes/memo';
import { letter } from './recipes/letter';
import { invoice } from './recipes/invoice';
import { proposal } from './recipes/proposal';
import { technicalSpec } from './recipes/technical-spec';
import { researchPaper, researchPaperTwoColumn } from './recipes/research-paper';
import { newsletter } from './recipes/newsletter';
import { novel } from './recipes/novel';
import { buildFromRecipe, recipeOperations, type Recipe } from './recipes/run';
import type { Operation } from '../operation-schema';
import { toError } from '../errors';
import type { PageSetup } from './lib';

import { DESIGN_VERSION, designVersionFor, type TemplateLook } from './themes';
export { DESIGN_VERSION, type TemplateLook };
export { LETTER, A4, type PageSetup } from './lib';

type Builder = (page: PageSetup, look?: TemplateLook) => Buffer;

/** The templates that are built from a recipe of public operations. */
export const RECIPES: Readonly<Record<string, Recipe>> = { invoice, letter, memo, newsletter, novel, proposal, report, 'research-paper': researchPaper, 'research-paper-two-column': researchPaperTwoColumn, 'technical-spec': technicalSpec };

function fromRecipe(name: string, recipe: Recipe): Builder {
  return (page, look) => buildFromRecipe(name, recipe, page, look);
}

const BUILDERS: Record<string, Builder> = {
  blank,
  report: fromRecipe('report', report),
  memo: fromRecipe('memo', memo),
  letter: fromRecipe('letter', letter),
  proposal: fromRecipe('proposal', proposal),
  invoice: fromRecipe('invoice', invoice),
  'technical-spec': fromRecipe('technical-spec', technicalSpec),
  'research-paper': fromRecipe('research-paper', researchPaper),
  'research-paper-two-column': fromRecipe('research-paper-two-column', researchPaperTwoColumn),
  novel: fromRecipe('novel', novel),
  newsletter: fromRecipe('newsletter', newsletter),
};

/** The names of the built-in templates. */
export const BUILDER_NAMES: readonly string[] = Object.keys(BUILDERS);

/** Builds a template for a page, with the look of a guide when one is given. Throws for a name that is not a template. */
export function buildTemplate(name: string, page: PageSetup, look?: TemplateLook): Buffer {
  const build = BUILDERS[name];
  if (!build) throw new Error(`unknown template '${name}'`);
  return build(page, look);
}

/** The operations that draw a template on the blank document of a page. Throws for a template that has no recipe yet. */
export function templateRecipe(name: string, page: PageSetup, look?: TemplateLook): Operation[] {
  const recipe = RECIPES[name];
  if (!recipe) throw toError('E_VALIDATION', `the template "${name}" has no recipe`, `templates with a recipe: ${Object.keys(RECIPES).join(', ')}.`);
  return recipeOperations(name, recipe, page, look);
}

/** The design version of a template this engine builds, or undefined for a name that is not one. */
export function designVersionOf(name: string): number | undefined {
  return name in BUILDERS ? designVersionFor(name) : undefined;
}
