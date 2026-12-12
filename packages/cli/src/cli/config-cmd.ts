/** `astra config show`, and the way a command takes its defaults from astra.json. */
import { CLI_NAME, EXIT_OK, type GlobalOpts, print, printJson, printStderr } from './output';
import { failHuman } from './errors';
import type { PageFlags } from './page-flags';
import { hasHelpFlag, printCommandHelp, usage } from './usage';
import { CONFIG_KEYS, CONFIG_NAME, projectConfig, type ConfigKey } from './project-config';

/**
 * The defaults of astra.json for one command. `take` gives the value of a key that a flag did not give, and `note` says in one line which were
 * taken and from where, so that nothing happens that the person cannot see.
 */
export function projectDefaults(): { peek: (key: ConfigKey) => string | undefined; take: (key: ConfigKey, given: string | undefined) => string | undefined; note: () => void } {
  const config = projectConfig();
  const used = new Map<ConfigKey, string>();
  return {
    /** The value of a key, to decide whether it applies; `take` it when it does. */
    peek: (key) => config?.values[key],
    take: (key, given) => {
      if (given !== undefined) return given;
      const value = config?.values[key];
      if (value !== undefined) used.set(key, value);
      return value;
    },
    note: () => {
      if (config && used.size > 0) printStderr(`${CLI_NAME}: NOTE: from ${config.file}: ${[...used].map(([key, value]) => `${key} ${value}`).join(', ')}`);
    },
  };
}

/** The page flags that were not given, from astra.json. */
export function takePageDefaults(project: ReturnType<typeof projectDefaults>, flags: PageFlags): void {
  flags.size = project.take('pageSize', flags.size);
  flags.margins = project.take('margins', flags.margins);
  if (!flags.landscape && !flags.portrait) {
    const orientation = project.take('orientation', undefined);
    if (orientation === 'landscape') flags.landscape = true;
    else if (orientation === 'portrait') flags.portrait = true;
  }
}

export async function cmdConfig(out: GlobalOpts, args: string[]): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'config');
  if (args[0] !== 'show' || args.length > 1) return usage(out, 'config takes: show');
  try {
    const config = projectConfig();
    if (config === undefined) {
      print(out, `No ${CONFIG_NAME} applies here (it is looked for in this folder and the folders above it, up to your home folder).`);
      print(out, `Its keys: ${Object.entries(CONFIG_KEYS).map(([key, flag]) => `${key} (${flag})`).join(', ')}`);
      printJson(out, { ok: true, file: null, values: {} });
      return EXIT_OK;
    }
    print(out, config.file);
    for (const [key, value] of Object.entries(config.values)) print(out, `  ${key.padEnd(12)} ${value}   default of ${CONFIG_KEYS[key as ConfigKey]}`);
    printJson(out, { ok: true, file: config.file, values: config.values });
    return EXIT_OK;
  } catch (err: unknown) {
    return failHuman(out, err, { fallbackCode: 'E_IO' });
  }
}
