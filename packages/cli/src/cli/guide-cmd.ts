import * as fs from 'fs';
import * as path from 'path';
import { describeStyleGuide, listStyleGuides, type StyleGuideDescription } from '@attentionform/astra-engine/internal';
import { isFileGuideRef, starterStyleGuide } from '@attentionform/astra-engine/internal';
import { CLI_NAME, EXIT_OK, type GlobalOpts, print, printJson } from './output';
import { failHuman } from './errors';
import { hasHelpFlag, printCommandHelp, usage } from './usage';

function description(ref: string): StyleGuideDescription {
  const value = ref.trim();
  if (!isFileGuideRef(value) || /^[a-z][a-z0-9+.-]+:\/\//i.test(value)) return describeStyleGuide(ref);
  // A guide file is read from where it is, as `--style-guide` reads it.
  const file = path.resolve(value);
  if (!fs.existsSync(file)) return describeStyleGuide(file);
  return describeStyleGuide(file, { allowedDir: path.dirname(fs.realpathSync(file)) });
}

function printDescription(out: GlobalOpts, guide: StyleGuideDescription): void {
  print(out, `${guide.name}  ${guide.file}`);
  if (guide.description) print(out, guide.description);
  let section = '';
  const width = Math.max(...guide.settings.map((s) => s.key.length));
  for (const setting of guide.settings) {
    if (setting.section !== section) {
      section = setting.section;
      print(out, `\n${section}`);
    }
    const value = setting.value ?? (setting.applies !== undefined ? `(not set; composed content takes ${setting.applies})` : '(not set)');
    print(out, `  ${setting.key.padEnd(width)}  ${value}\n  ${' '.repeat(width)}  ${setting.does}`);
  }
  for (const warning of guide.warnings) print(out, `\nNOTE: ${warning}`);
}

/** `astra guide list | show <name|path> | init <file>`. */
export async function cmdGuide(out: GlobalOpts, args: string[]): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'guide');
  const [sub, ...rest] = args;
  const force = sub === 'init' && rest.includes('--force');
  const words = rest.filter((a) => !(sub === 'init' && a === '--force'));
  const unknown = words.find((a) => a.startsWith('-'));
  if (unknown !== undefined) return usage(out, `guide: unknown flag "${unknown}"`);
  try {
    if (sub === 'list' && words.length === 0) {
      const guides = listStyleGuides();
      for (const guide of guides) print(out, `${guide.name.padEnd(12)} ${guide.summary}`);
      print(out, `\nSee what one sets: ${CLI_NAME} guide show <name>. Write your own: ${CLI_NAME} guide init brand.md`);
      printJson(out, { ok: true, guides });
      return EXIT_OK;
    }
    if (sub === 'show' && words.length === 1) {
      const guide = description(words[0]);
      printDescription(out, guide);
      printJson(out, { ok: true, guide });
      return EXIT_OK;
    }
    if (sub === 'init' && words.length === 1) {
      const file = words[0];
      if (!/\.(md|markdown)$/i.test(file)) return usage(out, `guide init writes a Markdown file: name it ${file}.md`);
      const dest = path.resolve(file);
      if (!force && fs.existsSync(dest)) return usage(out, `guide init: "${path.basename(dest)}" already exists (refusing to overwrite without --force)`);
      fs.mkdirSync(path.dirname(dest), { recursive: true });
      fs.writeFileSync(dest, starterStyleGuide(path.basename(dest).replace(/\.(md|markdown)$/i, '')), 'utf8');
      print(out, `CREATED ${file}\nEdit it, check it with ${CLI_NAME} guide show ${file}, and use it with --style-guide ${/[\\/]/.test(file) ? file : `./${file}`}`);
      printJson(out, { ok: true, file });
      return EXIT_OK;
    }
  } catch (err: unknown) {
    return failHuman(out, err, { file: words[0], fallbackCode: 'E_IO' });
  }
  return usage(out, 'guide takes: list | show <name|path> | init <file.md> [--force]');
}
