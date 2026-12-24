import * as fs from 'fs';
import * as path from 'path';
import { TEMPLATE_NAMES } from '@attentionform/astra-engine/internal';
import { closestNames, isFileGuideRef, listTemplates, previewTemplate, recipeOf } from '@attentionform/astra-engine/internal';
import { CLI_NAME, EXIT_OK, type GlobalOpts, print, printJson, printStderr } from './output';
import { pageOptionsFrom, readPageFlag, type PageFlags } from './page-flags';
import { failHuman } from './errors';
import { hasHelpFlag, printCommandHelp, usage } from './usage';
import { resolveNamedGuide } from './named-files';
import { projectDefaults } from './config-cmd';

/** `astra template list | preview <name> --out <png> | recipe <name>`. */
export async function cmdTemplate(out: GlobalOpts, args: string[]): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'template');
  const [sub, ...rest] = args;
  if (sub === 'list') {
    if (rest.length > 0) return usage(out, `template list takes no arguments (got "${rest[0]}")`);
    try {
      const templates = await listTemplates();
      for (const template of templates) {
        print(out, `${template.name.padEnd(15)} ${template.summary}`);
        const passages = template.passages > 0 ? `; and ${template.passages} passage${template.passages === 1 ? '' : 's'} to write` : '';
        if (template.fields.length > 0) print(out, `${' '.repeat(16)}fill: ${template.fields.join(', ')}${passages}`);
      }
      print(out, `\nSee one: ${CLI_NAME} template preview <name> --out page.png. Every name in a document: ${CLI_NAME} fill <file>`);
      printJson(out, { ok: true, templates });
      return EXIT_OK;
    } catch (err: unknown) {
      return failHuman(out, err, { fallbackCode: 'E_IO' });
    }
  }
  if (sub === 'recipe') return printRecipe(out, rest);
  if (sub !== 'preview') return usage(out, 'template takes: list | preview <name> --out <page.png> | recipe <name>');

  let name: string | undefined;
  let dest: string | undefined;
  let guide: string | undefined;
  let force = false;
  for (let i = 0; i < rest.length; i++) {
    const a = rest[i];
    if (a === '--force') force = true;
    else if (a === '--out') {
      dest = rest[++i];
      if (dest === undefined) return usage(out, 'template preview --out requires a file name');
    } else if (a.startsWith('--out=')) dest = a.slice('--out='.length);
    else if (a === '--style-guide') {
      guide = rest[++i];
      if (guide === undefined) return usage(out, 'template preview --style-guide requires a name or a path');
    } else if (a.startsWith('--style-guide=')) guide = a.slice('--style-guide='.length); else if (a.startsWith('-')) return usage(out, `template preview: unknown flag "${a}"`);
    else if (name === undefined) name = a;
    else return usage(out, `template preview takes one template (got also "${a}")`);
  }
  if (name === undefined || !dest) return usage(out, 'template preview needs a template name and --out <page.png>');
  if (!(TEMPLATE_NAMES as readonly string[]).includes(name)) {
    const near = closestNames(name, TEMPLATE_NAMES)[0];
    return usage(out, `there is no built-in template "${name}"${near ? `; did you mean "${near}"?` : ''} (${TEMPLATE_NAMES.join(', ')})`);
  }
  if (!/\.png$/i.test(dest)) return usage(out, `template preview writes a PNG image: name it ${dest}.png`);
  const file = path.resolve(dest);
  if (!force && fs.existsSync(file)) return usage(out, `template preview: "${path.basename(file)}" already exists (refusing to overwrite without --force)`);
  try {
    // The picture is of what `create` gives here, so the guide of astra.json applies to it too.
    const project = projectDefaults();
    guide = project.take('styleGuide', guide);
    project.note();
    const resolved = guide === undefined ? undefined : resolveNamedGuide(guide);
    // A guide file was found and read by the rule of `--style-guide`; a bundled guide goes by its name.
    const look = resolved && isFileGuideRef(guide!) ? { styleGuide: resolved.filePath, allowedDir: path.dirname(resolved.filePath) } : { styleGuide: guide };
    const image = await previewTemplate(name, look);
    fs.mkdirSync(path.dirname(file), { recursive: true });
    fs.writeFileSync(file, image);
    print(out, `CREATED ${dest} (first page of the ${name} template${guide ? `, style guide ${guide}` : ''})`);
    for (const warning of resolved?.warnings ?? []) print(out, `NOTE: ${warning}`);
    printJson(out, { ok: true, file: dest, template: name, ...(resolved && resolved.warnings.length > 0 ? { warnings: resolved.warnings } : {}) });
    return EXIT_OK;
  } catch (err: unknown) {
    return failHuman(out, err, { file: dest, fallbackCode: 'E_IO' });
  }
}

/** `astra template recipe <name>`: the operations that draw a built-in template, as `astra batch` takes them. */
function printRecipe(out: GlobalOpts, args: string[]): number {
  let name: string | undefined;
  let guide: string | undefined;
  const pageFlags: PageFlags = {};
  for (let i = 0; i < args.length; i++) {
    const read = readPageFlag('template recipe', args, i, pageFlags);
    if (read !== null) {
      if ('error' in read) return usage(out, read.error);
      i = read.last;
      continue;
    }
    const a = args[i];
    if (a === '--style-guide') {
      guide = args[++i];
      if (guide === undefined) return usage(out, 'template recipe --style-guide requires a name or a path');
    } else if (a.startsWith('--style-guide=')) guide = a.slice('--style-guide='.length);
    else if (a.startsWith('-')) return usage(out, `template recipe: unknown flag "${a}"`);
    else if (name === undefined) name = a;
    else return usage(out, `template recipe takes one template (got also "${a}")`);
  }
  if (name === undefined) return usage(out, 'template recipe needs a template name');
  const page = pageOptionsFrom('template recipe', pageFlags);
  if (page !== undefined && 'error' in page) return usage(out, page.error);
  try {
    const project = projectDefaults();
    guide = project.take('styleGuide', guide);
    project.note();
    const resolved = guide === undefined ? undefined : resolveNamedGuide(guide);
    const look = resolved && isFileGuideRef(guide!) ? { styleGuide: resolved.filePath, allowedDir: path.dirname(resolved.filePath) } : { styleGuide: guide };
    const made = recipeOf(name, { ...look, ...(page === undefined ? {} : { page }) });
    for (const warning of made.warnings) printStderr(`${CLI_NAME}: NOTE: ${warning}`);
    if (out.json) printJson(out, { ok: true, template: name, operations: made.operations });
    else print(out, JSON.stringify(made.operations, null, 2));
    return EXIT_OK;
  } catch (err: unknown) {
    return failHuman(out, err, { fallbackCode: 'E_VALIDATION' });
  }
}
