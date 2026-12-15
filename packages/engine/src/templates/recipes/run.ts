/**
 * Builds a template from its recipe: the blank document of the design, then the recipe's operations, run as a user's batch would run them. A
 * recipe holds public operations only, so that a printed recipe is a worked example of every drawing feature it uses.
 */
import type { OperationEngine } from '../../operation-engine';
import type { Operation } from '../../operation-schema';
import type { DocxParser } from '../../parser';
import { runReproducibly } from '../../zip-hardening';
import { DESIGN, designVersionFor, themed, type TemplateLook } from '../themes';
import { buildPackage, p, type PageSetup } from '../lib';
import type { Theme } from '../design';

/** What a recipe is given: the page it draws on, the colours and fonts of the design (with the guide's look), and the blank document's only paragraph. */
export interface RecipeContext {
  page: PageSetup;
  theme: Theme;
  /** The look of a style guide, when there is one: a recipe that sets its own fonts and colours (the novel) starts from it. */
  look?: TemplateLook;
  /** The id of the empty paragraph a blank document holds, which a recipe uses or removes. */
  blank: string;
}

export type Recipe = (context: RecipeContext) => Operation[];

/**
 * The engine and the parser run a recipe. They are not imported here: the engine loads the schema, which loads the parser, which loads the
 * templates, so the engine hands itself over when it is loaded (see the end of operation-engine.ts).
 */
export interface RecipeRuntime {
  OperationEngine: typeof OperationEngine;
  DocxParser: typeof DocxParser;
}
let runtime: RecipeRuntime | undefined;
export function registerRecipeRuntime(given: RecipeRuntime): void {
  runtime = given;
}
function engine(): RecipeRuntime {
  if (!runtime) throw new Error('a template recipe runs on the operation engine, which is not loaded: import it before building a template');
  return runtime;
}

function open(name: string, page: PageSetup, look: TemplateLook | undefined): { parser: DocxParser; context: RecipeContext } {
  const theme = themed(DESIGN, look);
  const base = buildPackage({ theme, template: name, designVersion: designVersionFor(name), body: p('', { style: 'Normal' }), page });
  const parser = new (engine().DocxParser)(base);
  return { parser, context: { page, theme, ...(look ? { look } : {}), blank: parser.readAST().sections[0].nodes[0].id } };
}

/** The operations of a recipe for a page, as they run on the blank document of that page. */
export function recipeOperations(name: string, recipe: Recipe, page: PageSetup, look?: TemplateLook): Operation[] {
  return runReproducibly(() => recipe(open(name, page, look).context));
}

/**
 * The logo of a style guide: it replaces the sample logo of a template that has a logo place, and goes in the header too when the guide asks: a small picture at the left of the header, floating, so the header text and its height stay as they are.
 * These are not part of the recipe, which holds no picture data: a printed recipe is the same for every guide.
 */
/** The section whose header the pages show: the first, or the one after a cover that bleeds to the paper's edge and has no header of its own. */
function headerSection(operations: Operation[]): number {
  const bleed = operations.find((op) => op.action === 'pageSetup' && (op as { bleed?: boolean }).bleed === true) as { sectionIndex?: number } | undefined;
  return bleed ? (bleed.sectionIndex ?? 1) + 1 : 1;
}

export function logoOperations(operations: Operation[], look: TemplateLook | undefined, page: PageSetup): Operation[] {
  if (look?.logo === undefined) return [];
  const hasPlace = operations.some((op) => op.action === 'image' && (op as { sample?: string }).sample === 'logo');
  return [
    ...(hasPlace ? [{ action: 'fill', values: { logo: { fileData: look.logo } } } as Operation] : []),
    ...(look.logoInHeader ? [{ action: 'image', operation: 'insert', target: 'header', sectionIndex: headerSection(operations), fileData: look.logo, width: '0.7in', wrapMode: 'inFrontOfText', relativeTo: 'page', x: `${((page.left + (page.gutter ?? 0)) / 1440).toFixed(3)}in`, y: `${(Math.max(page.header - 200, 160) / 1440).toFixed(3)}in`, placeholder: { name: 'logo' } } as Operation] : []),
  ];
}

/** The template as bytes. The same page and look give the same bytes. */
export function buildFromRecipe(name: string, recipe: Recipe, page: PageSetup, look?: TemplateLook): Buffer {
  return runReproducibly(() => {
    const { parser, context } = open(name, page, look);
    const operations = recipe(context);
    const result = new (engine().OperationEngine)(parser.readAST(), parser).executeBatchSync({ operations: [...operations, ...logoOperations(operations, look, context.page)] });
    if (!result.success) throw new Error(`the recipe of '${name}' failed at operation ${result.errors[0]?.operationIndex}: ${result.errors[0]?.error}`);
    return parser.rezip();
  });
}
