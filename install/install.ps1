<#
.SYNOPSIS
Installs the standalone astra program (and its validator) on Windows.

.DESCRIPTION
  irm https://github.com/Attentionform/astra/releases/latest/download/install.ps1 | iex
  .\install.ps1 [-Version 0.6.0] [-Dir <folder>] [-NoPath] [-Uninstall]
              [-Assistants <names|all|none>] [-AllowedDir <folder>] [-NoSkill] [-NoMcp] [-Yes] [-NoSetup]

The program and ooxml-validator.exe go into one folder (default %LOCALAPPDATA%\Programs\astra), which is added to the user's PATH. The script
downloads SHA256SUMS and the archive, checks the checksum, and only then replaces the installed files. Running it again upgrades. It needs no
administrator rights. Then it runs `astra setup`, which asks which AI assistants to connect (skill and MCP server) and which folder they may
use; with redirected input, or with -NoSetup, it changes no assistant. -Uninstall takes out what setup put in, and the program. Environment: ASTRA_VERSION, ASTRA_INSTALL_DIR, and ASTRA_DOWNLOAD_BASE (default https://github.com/Attentionform/astra/releases,
with the layout of GitHub releases: <base>/latest/download/<file> and <base>/download/v<version>/<file>).
#>
param(
  [string]$Version = $env:ASTRA_VERSION,
  [string]$Dir = $env:ASTRA_INSTALL_DIR,
  [switch]$NoPath,
  [switch]$Uninstall,
  [string]$Assistants,
  [string]$AllowedDir,
  [switch]$NoSkill,
  [switch]$NoMcp,
  [switch]$Yes,
  [switch]$NoSetup
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

function Stop-Install([string]$Message) {
  throw "$Message"
}
# Under `irm ... | iex` the script runs in the user's own window, where `exit` would close it before the message can be read.
# So the window is only left with an exit code when the script runs as a file.
$asFile = [bool]$PSCommandPath

try {

$Base = $env:ASTRA_DOWNLOAD_BASE
if (-not $Base) { $Base = 'https://github.com/Attentionform/astra/releases' }
# What is fetched from here is run, so plain HTTP, which anyone on the way can change, is refused (as `astra update` does).
if ($Base -notmatch '^(https://|file:|http://(127\.0\.0\.1|localhost)[:/])') { throw "ASTRA_DOWNLOAD_BASE must be an https:// or file: address, not $Base" }
if (-not $Dir) { $Dir = Join-Path $env:LOCALAPPDATA 'Programs\astra' }

# The same folder, whether the PATH entry spells it out or uses a variable such as %LOCALAPPDATA%.
function Test-SameFolder([string]$A, [string]$B) {
  $x = [Environment]::ExpandEnvironmentVariables($A).TrimEnd('\')
  $y = [Environment]::ExpandEnvironmentVariables($B).TrimEnd('\')
  return ($x -ieq $y)
}

# The licence files that the release carries are kept in the folder astra-licenses beside the program: the program folder is shared with other tools.
$notices = @('LICENSE', 'NOTICE', 'THIRD_PARTY_NOTICES.md', 'BUN-NOTICES.md', 'LGPL-2.0.txt', 'LGPL-2.1.txt', 'BUNDLED-NOTICES.txt', 'DOTNET-LICENSE.TXT', 'THIRD-PARTY-NOTICES.TXT')

function Remove-FromUserPath([string]$Folder) {
  $current = [Environment]::GetEnvironmentVariable('Path', 'User')
  if (-not $current) { return }
  $kept = @($current.Split(';') | Where-Object { $_ -and -not (Test-SameFolder $_ $Folder) })
  [Environment]::SetEnvironmentVariable('Path', ($kept -join ';'), 'User')
}

if ($Uninstall) {
  # What setup put into the assistants goes first: it needs the program.
  $program = Join-Path $Dir 'astra.exe'
  if (Test-Path -LiteralPath $program) {
    # A program that cannot run (damaged, or built for another processor) must not stop the uninstall.
    try {
      & $program setup --remove
      if ($LASTEXITCODE -ne 0) { Write-Output 'note: some assistant settings were not changed (see above)' }
    } catch {
      Write-Output "note: the program did not run, so the assistant settings were not changed: $($_.Exception.Message)"
    }
  }
  foreach ($f in @('astra.exe', 'ooxml-validator.exe')) {
    $p = Join-Path $Dir $f
    if (-not (Test-Path -LiteralPath $p)) { continue }
    try {
      Remove-Item -LiteralPath $p -Force
      Write-Output "removed $p"
    } catch {
      # An assistant that is open runs the program. A running program cannot be deleted on Windows, but it can be renamed.
      $old = "$p.$([Guid]::NewGuid().ToString('N')).old"
      Move-Item -LiteralPath $p -Destination $old -Force
      Write-Output "removed $p (it is still running: close your assistants, then delete $old)"
    }
  }
  $licences = Join-Path $Dir 'astra-licenses'
  foreach ($f in $notices) { Remove-Item -LiteralPath (Join-Path $licences $f) -Force -ErrorAction SilentlyContinue }
  if ((Test-Path -LiteralPath $licences) -and -not (Get-ChildItem -LiteralPath $licences -Force)) { Remove-Item -LiteralPath $licences -Force }
  if (-not $NoPath) { Remove-FromUserPath $Dir }
  if ($asFile) { exit 0 }
  return
}

$arch = $env:PROCESSOR_ARCHITEW6432
if (-not $arch) { $arch = $env:PROCESSOR_ARCHITECTURE }
# PowerShell on another system has no PROCESSOR_ARCHITECTURE; the runtime knows (X64, Arm64).
if (-not $arch) { $arch = [string][System.Runtime.InteropServices.RuntimeInformation]::OSArchitecture }
switch ($arch) {
  'AMD64' { $cpu = 'x64' }
  'X64' { $cpu = 'x64' }
  'ARM64' { $cpu = 'arm64' }
  default { Stop-Install "this processor ($arch) is not supported. Remedy: use the npm package, which needs Node.js." }
}
$target = "win32-$cpu"

if ($Version) {
  if ($Version -notmatch '^\d+\.\d+\.\d+$') { Stop-Install "'$Version' is not a version. Remedy: use a form like 0.6.0." }
  $url = "$Base/download/v$Version"
} else {
  $url = "$Base/latest/download"
}

$tmp = Join-Path ([IO.Path]::GetTempPath()) ("astra-install-" + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tmp | Out-Null
try {
  try { Invoke-WebRequest -UseBasicParsing -Uri "$url/SHA256SUMS" -OutFile (Join-Path $tmp 'SHA256SUMS') }
  catch { Stop-Install "cannot download $url/SHA256SUMS. Remedy: check the network and the version." }
  $line = Get-Content -LiteralPath (Join-Path $tmp 'SHA256SUMS') | Where-Object { $_ -match "^[0-9a-fA-F]{64}  astra-\d[^ /\\]*-$target\.zip$" } | Select-Object -First 1
  if (-not $line) { Stop-Install "this release has no build for $target." }
  $want = $line.Substring(0, 64).ToLowerInvariant()
  $archive = $line.Substring(66)

  $zip = Join-Path $tmp $archive
  try { Invoke-WebRequest -UseBasicParsing -Uri "$url/$archive" -OutFile $zip }
  catch { Stop-Install "cannot download $url/$archive." }
  $got = (Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash.ToLowerInvariant()
  if ($got -ne $want) { Stop-Install "checksum mismatch for $archive (expected $want, got $got). Nothing was installed." }

  Expand-Archive -LiteralPath $zip -DestinationPath $tmp -Force
  $src = Join-Path $tmp ([IO.Path]::GetFileNameWithoutExtension($archive))
  if (-not ((Test-Path -LiteralPath (Join-Path $src 'astra.exe')) -and (Test-Path -LiteralPath (Join-Path $src 'ooxml-validator.exe')))) {
    Stop-Install 'the archive does not have the expected files. Nothing was installed.'
  }

  New-Item -ItemType Directory -Force -Path $Dir | Out-Null
  foreach ($f in @('ooxml-validator.exe', 'astra.exe')) {
    $dest = Join-Path $Dir $f
    # A running program cannot be overwritten on Windows, but it can be renamed.
    if (Test-Path -LiteralPath $dest) {
      # A name of its own: the file of an earlier upgrade may still be in use.
      $old = "$dest.$([Guid]::NewGuid().ToString('N')).old"
      Move-Item -LiteralPath $dest -Destination $old -Force
    }
    Copy-Item -LiteralPath (Join-Path $src $f) -Destination $dest -Force
    # A program that is running keeps its old file: it is removed by a later install.
    foreach ($left in @(Get-ChildItem -LiteralPath $Dir -Filter "$f*.old" -Force)) {
      Remove-Item -LiteralPath $left.FullName -Force -ErrorAction SilentlyContinue
      if (Test-Path -LiteralPath $left.FullName) { Write-Output "note: $($left.FullName) is still in use; a later install removes it" }
    }
  }
  $licences = Join-Path $Dir 'astra-licenses'
  New-Item -ItemType Directory -Force -Path $licences | Out-Null
  foreach ($f in $notices) {
    $from = Join-Path $src $f
    if (Test-Path -LiteralPath $from) { Copy-Item -LiteralPath $from -Destination (Join-Path $licences $f) -Force }
  }

  if (-not $NoPath) {
    $current = [Environment]::GetEnvironmentVariable('Path', 'User')
    $has = $current -and (@($current.Split(';') | Where-Object { $_ -and (Test-SameFolder $_ $Dir) }).Count -gt 0)
    if (-not $has) {
      $joined = if ($current) { "$current;$Dir" } else { $Dir }
      [Environment]::SetEnvironmentVariable('Path', $joined, 'User')
      Write-Output "added $Dir to your PATH; open a new terminal to use it"
    }
  }
  $shown = ''
  try { $shown = (& (Join-Path $Dir 'astra.exe') --version 2>$null) -replace '^astra ', '' } catch { $shown = '' }
  Write-Output "installed astra $shown to $Dir"

  if (-not $NoSetup) {
    $setup = @('setup')
    if ($Assistants) { $setup += @('--assistants', $Assistants) }
    if ($AllowedDir) { $setup += @('--allowed-dir', $AllowedDir) }
    if ($NoSkill) { $setup += '--no-skill' }
    if ($NoMcp) { $setup += '--no-mcp' }
    if ($Yes) { $setup += '--yes' }
    if ($setup.Count -gt 1 -or -not [Console]::IsInputRedirected) {
      & (Join-Path $Dir 'astra.exe') @setup
      if ($LASTEXITCODE -ne 0) { Write-Output "note: astra is installed, but setup was not complete. Run it again: astra setup" }
    } else {
      Write-Output 'to connect your AI assistants, run: astra setup'
    }
  }
}
finally {
  Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}
} catch {
  [Console]::Error.WriteLine("install.ps1: $($_.Exception.Message)")
  if ($asFile) { exit 1 }
}
