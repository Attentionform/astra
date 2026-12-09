<#
.SYNOPSIS
Installs the standalone astra program (and its validator) on Windows.

.DESCRIPTION
  irm https://github.com/Attentionform/astra/releases/latest/download/install.ps1 | iex
  .\install.ps1 [-Version 0.5.4] [-Dir <folder>] [-NoPath] [-Uninstall]

The program and ooxml-validator.exe go into one folder (default %LOCALAPPDATA%\Programs\astra), which is added to the user's PATH. The script
downloads SHA256SUMS and the archive, checks the checksum, and only then replaces the installed files. Running it again upgrades. It needs no
administrator rights. Environment: ASTRA_VERSION, ASTRA_INSTALL_DIR, and ASTRA_DOWNLOAD_BASE (default https://github.com/Attentionform/astra/releases,
with the layout of GitHub releases: <base>/latest/download/<file> and <base>/download/v<version>/<file>).
#>
param(
  [string]$Version = $env:ASTRA_VERSION,
  [string]$Dir = $env:ASTRA_INSTALL_DIR,
  [switch]$NoPath,
  [switch]$Uninstall
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

function Stop-Install([string]$Message) {
  [Console]::Error.WriteLine("install.ps1: $Message")
  exit 1
}

$Base = $env:ASTRA_DOWNLOAD_BASE
if (-not $Base) { $Base = 'https://github.com/Attentionform/astra/releases' }
if (-not $Dir) { $Dir = Join-Path $env:LOCALAPPDATA 'Programs\astra' }

function Remove-FromUserPath([string]$Folder) {
  $current = [Environment]::GetEnvironmentVariable('Path', 'User')
  if (-not $current) { return }
  $kept = @($current.Split(';') | Where-Object { $_ -and ($_.TrimEnd('\') -ine $Folder.TrimEnd('\')) })
  [Environment]::SetEnvironmentVariable('Path', ($kept -join ';'), 'User')
}

if ($Uninstall) {
  foreach ($f in @('astra.exe', 'ooxml-validator.exe')) {
    $p = Join-Path $Dir $f
    if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Force; Write-Output "removed $p" }
  }
  if (-not $NoPath) { Remove-FromUserPath $Dir }
  exit 0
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
  if ($Version -notmatch '^\d+\.\d+\.\d+$') { Stop-Install "'$Version' is not a version. Remedy: use a form like 0.5.4." }
  $url = "$Base/download/v$Version"
} else {
  $url = "$Base/latest/download"
}

$tmp = Join-Path ([IO.Path]::GetTempPath()) ("astra-install-" + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tmp | Out-Null
try {
  try { Invoke-WebRequest -UseBasicParsing -Uri "$url/SHA256SUMS" -OutFile (Join-Path $tmp 'SHA256SUMS') }
  catch { Stop-Install "cannot download $url/SHA256SUMS. Remedy: check the network and the version." }
  $line = Get-Content -LiteralPath (Join-Path $tmp 'SHA256SUMS') | Where-Object { $_ -match "^[0-9a-fA-F]{64}  astra-\d[^ ]*-$target\.zip$" } | Select-Object -First 1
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
      $old = "$dest.old"
      Remove-Item -LiteralPath $old -Force -ErrorAction SilentlyContinue
      Move-Item -LiteralPath $dest -Destination $old -Force
    }
    Copy-Item -LiteralPath (Join-Path $src $f) -Destination $dest -Force
    Remove-Item -LiteralPath "$dest.old" -Force -ErrorAction SilentlyContinue
  }

  if (-not $NoPath) {
    $current = [Environment]::GetEnvironmentVariable('Path', 'User')
    $has = $current -and (@($current.Split(';') | Where-Object { $_.TrimEnd('\') -ieq $Dir.TrimEnd('\') }).Count -gt 0)
    if (-not $has) {
      $joined = if ($current) { "$current;$Dir" } else { $Dir }
      [Environment]::SetEnvironmentVariable('Path', $joined, 'User')
      Write-Output "added $Dir to your PATH; open a new terminal to use it"
    }
  }
  $shown = ''
  try { $shown = (& (Join-Path $Dir 'astra.exe') --version 2>$null) -replace '^astra ', '' } catch { $shown = '' }
  Write-Output "installed astra $shown to $Dir"
}
finally {
  Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}
