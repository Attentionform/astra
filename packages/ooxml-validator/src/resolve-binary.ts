// Adapted from xarsh/ooxml-validator (MIT). See LICENSE-MIT-xarsh.

import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const __dirname = path.dirname(fileURLToPath(import.meta.url));

function detectRid(): string {
  const platform = process.platform;
  const arch = process.arch;

  if (platform === 'darwin' && arch === 'arm64') return 'darwin-arm64';
  if (platform === 'darwin' && arch === 'x64') return 'darwin-x64';
  if (platform === 'linux' && arch === 'arm64') return 'linux-arm64';
  if (platform === 'linux' && arch === 'x64') return 'linux-x64';
  if (platform === 'win32' && arch === 'arm64') return 'win32-arm64';
  if (platform === 'win32' && arch === 'x64') return 'win32-x64';

  throw new Error(`No embedded OOXML validator binary for platform: ${platform} ${arch}`);
}

function dotnetRid(npmRid: string): string {
  if (npmRid.startsWith('darwin-')) return npmRid.replace('darwin-', 'osx-');
  if (npmRid.startsWith('win32-')) return npmRid.replace('win32-', 'win-');
  return npmRid;
}

/** Names of the programs that run a script, as opposed to a program that has the script inside it. */
const GENERIC_RUNTIMES = new Set(['node', 'nodejs', 'bun', 'deno']);

/**
 * The validator that a standalone install keeps beside its executable, or null. Only a program that has its own code inside (a single-file
 * binary) looks here; a plain `node` or `bun` does not, so a file next to the runtime is never run by accident.
 */
function siblingValidator(execPath: string, binName: string): string | null {
  const program = path.basename(execPath).replace(/\.exe$/i, '').toLowerCase();
  if (GENERIC_RUNTIMES.has(program)) return null;
  const candidate = path.join(path.dirname(execPath), binName);
  return fs.existsSync(candidate) ? candidate : null;
}

/**
 * A program cannot be started from inside an Electron `.asar` archive: the file is not on disk. electron-builder (with `asarUnpack`) and
 * `@electron/asar` (with `--unpack`) put the files that must run in a folder next to the archive, `<name>.asar.unpacked`, at the same relative
 * path. This returns that path when `file` is inside an archive and the unpacked file exists; otherwise `file` is returned as it is.
 */
export function toUnpackedPath(file: string): string {
  const match = /^(.*?\.asar)([\\/].*)$/i.exec(file);
  if (!match) return file;
  const unpacked = `${match[1]}.unpacked${match[2]}`;
  return fs.existsSync(unpacked) ? unpacked : file;
}

/** The message for a validator that sits inside an archive and has not been unpacked. */
const ASAR_REMEDY =
  'The validator is inside an Electron .asar archive, where it cannot run. Unpack it: with electron-builder set ' +
  `"asarUnpack": ["**/node_modules/@attentionform/ooxml-validator-*/**"] in the build configuration; with @electron/asar pass --unpack "**/ooxml-validator-*/**".`;

export function resolveBinaryDetails(options: { execPath?: string } = {}): { binaryPath: string; platformPackage: string } {
  // 1. Explicit environment variable override
  const env = process.env.OOXML_VALIDATOR_CLI;
  if (env && env.trim().length > 0) {
    return {
      binaryPath: env.trim(),
      platformPackage: 'env:OOXML_VALIDATOR_CLI',
    };
  }

  const npmRid = detectRid();
  const binName = npmRid.startsWith('win32-') ? 'ooxml-validator.exe' : 'ooxml-validator';
  const pkgName = `@attentionform/ooxml-validator-${npmRid}`;

  // 2. Beside the executable, for a standalone install that has no node_modules
  const beside = siblingValidator(options.execPath ?? process.execPath, binName);
  if (beside) return { binaryPath: beside, platformPackage: 'sibling:execPath' };

  // 3. Platform optionalDependency package
  let requireErr: unknown;
  let resolved: string | undefined;
  try {
    resolved = require.resolve(`${pkgName}/${binName}`);
  } catch (e) {
    requireErr = e;
  }
  if (resolved !== undefined) {
    const binaryPath = toUnpackedPath(resolved);
    if (/\.asar[\\/]/i.test(binaryPath)) throw new Error(`${ASAR_REMEDY} (found ${resolved})`);
    return { binaryPath, platformPackage: pkgName };
  }
  // 4. Local development fallback (built by dotnet publish into native/out/<rid>/)
  const localRid = dotnetRid(npmRid);
  const localDevPath = path.resolve(__dirname, '..', 'native', 'out', localRid, binName);
  if (fs.existsSync(localDevPath)) {
    return {
      binaryPath: localDevPath,
      platformPackage: 'local:native/out',
    };
  }

  const missing = new Error(
    `Missing optional dependency ${pkgName} for ${process.platform}-${process.arch} (${pkgName}/${binName}): the Word file validator is not installed. ` +
      `In a source checkout, build it (npm run build:native; looked for ${localDevPath}).` +
      // The first line only: Node adds the stack of modules that asked.
      (requireErr ? ` Underlying error: ${(requireErr as Error).message.split('\n')[0]}` : ''),
  );
  // Read by the tools that report a failure with advice of its own, so that it is this advice.
  throw Object.assign(missing, {
    code: 'E_DEPENDENCY',
    remedy: `install the validator with "npm install ${pkgName}" (add -g when ASTra is installed with -g; optional packages must not be skipped), or set OOXML_VALIDATOR_CLI to a validator program`,
  });
}

export function resolveEmbeddedBinary(options: { execPath?: string } = {}): string {
  return resolveBinaryDetails(options).binaryPath;
}
