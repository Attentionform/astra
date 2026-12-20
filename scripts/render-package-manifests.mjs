#!/usr/bin/env node
/**
 * Writes the Homebrew formula and the WinGet manifest for a release, from the SHA256SUMS that scripts/package-standalone.mjs made.
 *
 *   node scripts/render-package-manifests.mjs --sums <SHA256SUMS> --version <x.y.z> [--out-dir dist-standalone/manifests] [--base-url <url>]
 *
 * --base-url replaces https://github.com/Attentionform/astra/releases/download, to test a formula against archives on disk (a file:// URL).
 *
 * Nothing is submitted anywhere: the output is for a person to review and send to the Homebrew tap and to winget-pkgs.
 */
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

function option(name) {
  const i = process.argv.indexOf(name);
  return i >= 0 ? process.argv[i + 1] : undefined;
}

function fail(message) {
  console.error(`render-package-manifests: ${message}`);
  process.exit(1);
}

const sumsPath = option('--sums');
const version = option('--version') ?? JSON.parse(readFileSync(path.join(root, 'packages/cli/package.json'), 'utf8')).version;
if (!sumsPath) fail('--sums must name the SHA256SUMS file. Remedy: run scripts/package-standalone.mjs for each target first.');
const RELEASES = option('--base-url') ?? 'https://github.com/Attentionform/astra/releases/download';
const outDir = path.resolve(option('--out-dir') ?? path.join(root, 'dist-standalone', 'manifests'));

const sums = new Map();
for (const line of readFileSync(sumsPath, 'utf8').split('\n')) {
  const m = /^([0-9a-f]{64}) {2}(astra-(\d+\.\d+\.\d+)-([a-z0-9]+-[a-z0-9]+)\.(?:tar\.gz|zip))$/.exec(line);
  if (m && m[3] === version) sums.set(m[4], { file: m[2], sha: m[1] });
}
for (const t of ['darwin-arm64', 'darwin-x64', 'linux-arm64', 'linux-x64', 'win32-x64', 'win32-arm64']) {
  if (!sums.has(t)) fail(`${sumsPath} has no archive of version ${version} for ${t}. Remedy: package every target first.`);
}
const url = (t) => `${RELEASES}/v${version}/${sums.get(t).file}`;
const sha = (t) => sums.get(t).sha;

mkdirSync(outDir, { recursive: true });

const formula = `class Astra < Formula
  desc "Edit, inspect and validate Word documents from the command line, MCP and a worker"
  homepage "https://github.com/Attentionform/astra"
  version "${version}"
  license "BUSL-1.1"

  on_macos do
    on_arm do
      url "${url('darwin-arm64')}"
      sha256 "${sha('darwin-arm64')}"
    end
    on_intel do
      url "${url('darwin-x64')}"
      sha256 "${sha('darwin-x64')}"
    end
  end

  on_linux do
    on_arm do
      url "${url('linux-arm64')}"
      sha256 "${sha('linux-arm64')}"
    end
    on_intel do
      url "${url('linux-x64')}"
      sha256 "${sha('linux-x64')}"
    end
  end

  def install
    # The validator must stay next to the program: astra looks for it there.
    bin.install "astra"
    bin.install "ooxml-validator"
    # uniq: a disk that ignores case can list one file for both *.txt and *.TXT, and a file is moved only once.
    (pkgshare/"licenses").install Dir["*.md", "*.txt", "*.TXT", "LICENSE", "NOTICE"].uniq
  end

  test do
    assert_match version.to_s, shell_output("#{bin}/astra --version")
    system bin/"astra", "create", testpath/"t.docx"
    assert_path_exists testpath/"t.docx"
    system bin/"astra", "validate", testpath/"t.docx"
  end
end
`;
writeFileSync(path.join(outDir, 'astra.rb'), formula);

const id = 'Attentionform.Astra';
const wingetDir = path.join(outDir, 'winget', 'manifests', 'a', 'Attentionform', 'Astra', version);
mkdirSync(wingetDir, { recursive: true });
const schema = 'https://aka.ms/winget-manifest';
const header = (kind) => `# yaml-language-server: $schema=${schema}.${kind}.1.6.0.schema.json\nPackageIdentifier: ${id}\nPackageVersion: ${version}\n`;
writeFileSync(path.join(wingetDir, `${id}.yaml`), `${header('version')}DefaultLocale: en-US\nManifestType: version\nManifestVersion: 1.6.0\n`);
writeFileSync(
  path.join(wingetDir, `${id}.locale.en-US.yaml`),
  `${header('defaultLocale')}PackageLocale: en-US\nPublisher: Attentionform\nPackageName: ASTra\nPackageUrl: https://github.com/Attentionform/astra\nLicense: BUSL-1.1\nShortDescription: Edit, inspect and validate Word documents from the command line, MCP and a worker.\nMoniker: astra\nManifestType: defaultLocale\nManifestVersion: 1.6.0\n`
);
const installer = (arch, t) => `  - Architecture: ${arch}
    InstallerType: zip
    NestedInstallerType: portable
    NestedInstallerFiles:
      - RelativeFilePath: astra-${version}-${t}\\astra.exe
        PortableCommandAlias: astra
    InstallerUrl: ${url(t)}
    InstallerSha256: ${sha(t).toUpperCase()}
`;
writeFileSync(
  path.join(wingetDir, `${id}.installer.yaml`),
  `${header('installer')}Commands:
  - astra
Installers:
${installer('x64', 'win32-x64')}${installer('arm64', 'win32-arm64')}ManifestType: installer
ManifestVersion: 1.6.0
`
);
console.log(`render-package-manifests: wrote ${outDir}`);
