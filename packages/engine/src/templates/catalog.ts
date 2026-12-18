/** The built-in templates, to look at before using one: what each is for, what there is to fill, and a picture of its first page. */
import { randomUUID } from 'crypto';
import * as fs from 'fs';
import { composeDocument } from '../compose/markdown';
import { toError } from '../errors';
import { TEMPLATE_NAMES, type TemplateName } from '../ooxml/new-document-parts';
import { DocxParser, templatePageAndLook } from '../parser';
import type { NewPageOptions } from './page';
import type { Operation } from '../operation-schema';
import { templateRecipe } from './index';
import { listPlaceholders, placeholderNames } from '../placeholders';
import { resolveStyleGuide, type ResolveStyleGuideOptions } from '../style-guide/resolve';
import { getVisualArtifactsDir, renderDocxToImages } from '../visual/renderer';

export interface TemplateSummary {
  name: TemplateName;
  summary: string;
  /** The short names that `fill` takes on a new document of this template, such as `title` or `client`. */
  fields: string[];
  /** How many places hold a sentence that says what to write there; `fill` without `--set` lists them. */
  passages: number;
}

const SUMMARIES: Record<TemplateName, string> = {
  blank: 'An empty page with styles, and no cover, header or design of its own.',
  report: 'A report with a cover, a contents page and numbered pages.',
  memo: 'A memo with a letterhead, its routing lines and action items.',
  letter: 'A business letter with sender, recipient, salutation and signature.',
  proposal: 'A proposal with a cover, contents, deliverables, budget and an acceptance signature.',
  invoice: 'An invoice with the parties, an items table, totals and payment details.',
  'technical-spec': 'A technical specification with a document-control cover and reference tables.',
  'research-paper': 'A research paper with a title block, abstract and numbered sections.',
  'research-paper-two-column': 'The research paper in two columns of 10 pt text, with the title block across the page.',
  novel: 'A manuscript with a title page and chapter layout.',
  newsletter: 'A newsletter with a masthead, columns and a short-item list.',
};

/** A placeholder that says what to write is a passage, not a field: it starts like an instruction, ends as a sentence or is long. */
const isPassage = (name: string): boolean =>
  /[.]$/.test(name) || name.split(/\s+/).length > 3 || /^(add|begin|close|describe|explain|give|how|interpret|open|report|restate|say|show|state|summarise|what|write) /.test(name);

const SAMPLE = `# A sample page

A paragraph of body text with **bold**, *italic*, a [link](https://example.com) and \`inline code\`.

## A table

| Item | Quarter | Amount |
|---|---|---:|
| Licences | Q1 | $12,400 |
| Support | Q2 | $3,150 |

> [!NOTE]
> A callout takes its colours from the style guide.

\`\`\`
astra create report.docx --template report
\`\`\`
`;

/** Every built-in template with one sentence and what there is to fill in it. */
export async function listTemplates(): Promise<TemplateSummary[]> {
  const out: TemplateSummary[] = [];
  for (const name of TEMPLATE_NAMES) {
    const parser = DocxParser.createNewDocument(name);
    const hits = listPlaceholders(parser, await parser.getAST());
    const names = hits.map((hit) => hit.slot?.toLowerCase() ?? placeholderNames(hit).short);
    const fields = [...new Set(names.filter((field) => !isPassage(field)))];
    out.push({ name, summary: SUMMARIES[name], fields, passages: names.filter(isPassage).length });
  }
  return out;
}

export interface TemplatePreviewOptions extends ResolveStyleGuideOptions {
  /** A guide name or path, to see the look it gives. */
  styleGuide?: string;
  dpi?: number;
}

/**
 * The first page of a built-in template as a PNG: the cover, for the templates that have one. `blank` shows a page of sample content, so that
 * the look of a style guide can be seen. It needs a renderer, and throws `E_DEPENDENCY` without one.
 */
export async function previewTemplate(name: string, options: TemplatePreviewOptions = {}): Promise<Buffer> {
  if (!(TEMPLATE_NAMES as readonly string[]).includes(name)) {
    throw toError('E_VALIDATION', `there is no built-in template "${name}"`, `name one of ${TEMPLATE_NAMES.join(', ')}`);
  }
  const guide = options.styleGuide === undefined ? undefined : resolveStyleGuide(options.styleGuide, options.allowedDir !== undefined ? { allowedDir: options.allowedDir } : undefined).config;
  const parser = DocxParser.createNewDocument(name as TemplateName, guide ? { guide } : {});
  if (name === 'blank') await composeDocument(parser, SAMPLE, guide ? { styleGuide: guide } : {});
  // The renderer writes only below its artifacts folder.
  const outDir = getVisualArtifactsDir(`preview-${randomUUID()}`);
  try {
    const rendered = await renderDocxToImages(parser.rezip(), { pages: [1], format: 'png', outDir, ...(options.dpi !== undefined ? { dpi: options.dpi } : {}) });
    return fs.readFileSync(rendered.images[0].path);
  } finally {
    fs.rmSync(outDir, { recursive: true, force: true });
  }
}

/** What `recipeOf` takes: the look of a guide and the page of the document, as `create` takes them. */
export interface TemplateRecipeOptions {
  styleGuide?: string;
  allowedDir?: string;
  page?: NewPageOptions;
}

/**
 * The operations that draw a built-in template on the blank document of a page, in the form that `batch` takes. They are a function of the
 * page and the guide, so a recipe printed for A4 differs from one printed for Letter. Throws `E_VALIDATION` for a template without a recipe.
 */
export function recipeOf(name: string, options: TemplateRecipeOptions = {}): { operations: Operation[]; warnings: string[] } {
  if (!(TEMPLATE_NAMES as readonly string[]).includes(name)) {
    throw toError('E_VALIDATION', `there is no built-in template "${name}"`, `name one of ${TEMPLATE_NAMES.join(', ')}`);
  }
  const resolved = options.styleGuide === undefined ? undefined : resolveStyleGuide(options.styleGuide, options.allowedDir !== undefined ? { allowedDir: options.allowedDir } : undefined);
  const { page, look, warnings } = templatePageAndLook(name, options.page, resolved?.config);
  return { operations: templateRecipe(name, page, look), warnings: [...(resolved?.warnings ?? []), ...warnings] };
}
