#!/bin/sh
# Installs the standalone `astra` program (and its validator) for Linux and macOS.
#
#   curl -fsSL https://github.com/Attentionform/astra/releases/latest/download/install.sh | sh
#   sh install.sh [--version <x.y.z>] [--dir <folder>] [--uninstall]
#
# The program and `ooxml-validator` go into one folder (default ~/.local/bin; the validator is found beside the program). The script downloads
# SHA256SUMS and the archive, checks the checksum, and only then replaces the installed files. Running it again upgrades. It writes nothing
# else and needs no root. Options may also come from the environment:
#   ASTRA_VERSION       version to install (default: the latest release)
#   ASTRA_INSTALL_DIR   folder to install into
#   ASTRA_DOWNLOAD_BASE where releases are (default https://github.com/Attentionform/astra/releases). It has the layout of GitHub releases:
#                       <base>/latest/download/<file> and <base>/download/v<version>/<file>. A file:// URL works.
set -eu

# The licence files that the release carries are kept beside the program.
NOTICES="LICENSE NOTICE VALIDATOR-NOTICE THIRD_PARTY_NOTICES.md DOTNET-LICENSE.TXT THIRD-PARTY-NOTICES.TXT"

BASE="${ASTRA_DOWNLOAD_BASE:-https://github.com/Attentionform/astra/releases}"
VERSION="${ASTRA_VERSION:-}"
DIR="${ASTRA_INSTALL_DIR:-$HOME/.local/bin}"
UNINSTALL=0

die() {
  printf 'install.sh: %s\n' "$1" >&2
  exit 1
}

while [ $# -gt 0 ]; do
  case "$1" in
    --version) [ $# -ge 2 ] || die "--version needs a value. Remedy: --version 0.5.4"; VERSION="$2"; shift 2 ;;
    --version=*) VERSION="${1#--version=}"; shift ;;
    --dir) [ $# -ge 2 ] || die "--dir needs a value. Remedy: --dir \$HOME/bin"; DIR="$2"; shift 2 ;;
    --dir=*) DIR="${1#--dir=}"; shift ;;
    --uninstall) UNINSTALL=1; shift ;;
    -h|--help) sed -n '2,16p' "$0" | sed 's/^# \{0,1\}//'; exit 0 ;;
    *) die "unknown option '$1'. Remedy: see --help." ;;
  esac
done

if [ "$UNINSTALL" = 1 ]; then
  for f in astra ooxml-validator; do
    if [ -e "$DIR/$f" ]; then rm -f "$DIR/$f"; printf 'removed %s\n' "$DIR/$f"; fi
  done
  for f in $NOTICES; do rm -f "$DIR/$f"; done
  exit 0
fi

case "$(uname -s)" in
  Linux) OS=linux ;;
  Darwin) OS=darwin ;;
  *) die "this system ($(uname -s)) is not supported by install.sh. Remedy: on Windows run install.ps1." ;;
esac
case "$(uname -m)" in
  x86_64|amd64) CPU=x64 ;;
  arm64|aarch64) CPU=arm64 ;;
  *) die "this processor ($(uname -m)) is not supported. Remedy: use the npm package, which needs Node.js." ;;
esac
TARGET="$OS-$CPU"

if command -v curl >/dev/null 2>&1; then
  fetch_web() { curl -fsSL --retry 2 -o "$2" "$1"; }
elif command -v wget >/dev/null 2>&1; then
  fetch_web() { wget -q -O "$2" "$1"; }
else
  die "neither curl nor wget is installed. Remedy: install one of them."
fi
# A file:// address (ASTRA_DOWNLOAD_BASE=file:///folder) is copied: wget does not read it.
fetch() {
  case "$1" in
    file://*) cp "${1#file://}" "$2" ;;
    *) fetch_web "$1" "$2" ;;
  esac
}
if command -v sha256sum >/dev/null 2>&1; then
  sha256() { sha256sum "$1" | cut -d' ' -f1; }
elif command -v shasum >/dev/null 2>&1; then
  sha256() { shasum -a 256 "$1" | cut -d' ' -f1; }
else
  die "no sha256sum or shasum found, so the download cannot be checked. Remedy: install coreutils."
fi

if [ -n "$VERSION" ]; then
  case "$VERSION" in
    [0-9]*.[0-9]*.[0-9]*) ;;
    *) die "'$VERSION' is not a version. Remedy: use a form like 0.5.4." ;;
  esac
  URL="$BASE/download/v$VERSION"
else
  URL="$BASE/latest/download"
fi

TMP="$(mktemp -d "${TMPDIR:-/tmp}/astra-install.XXXXXX")" || die "cannot make a temporary folder"
trap 'rm -rf "$TMP"' EXIT INT TERM

fetch "$URL/SHA256SUMS" "$TMP/SHA256SUMS" || die "cannot download $URL/SHA256SUMS. Remedy: check the network and the version."
LINE="$(grep -E "  astra-[0-9][^ ]*-$TARGET\.tar\.gz\$" "$TMP/SHA256SUMS" | head -n 1 || true)"
[ -n "$LINE" ] || die "this release has no build for $TARGET."
WANT="${LINE%%  *}"
ARCHIVE="${LINE#*  }"

fetch "$URL/$ARCHIVE" "$TMP/$ARCHIVE" || die "cannot download $URL/$ARCHIVE."
GOT="$(sha256 "$TMP/$ARCHIVE")"
[ "$GOT" = "$WANT" ] || die "checksum mismatch for $ARCHIVE (expected $WANT, got $GOT). Nothing was installed."

tar -xzf "$TMP/$ARCHIVE" -C "$TMP" || die "cannot unpack $ARCHIVE. Nothing was installed."
SRC="$TMP/${ARCHIVE%.tar.gz}"
[ -f "$SRC/astra" ] && [ -f "$SRC/ooxml-validator" ] || die "the archive does not have the expected files. Nothing was installed."

mkdir -p "$DIR" || die "cannot make $DIR. Remedy: pass --dir with a folder you can write to."
# Copy next to the target first, then rename: a program that is running is not overwritten half way.
for f in ooxml-validator astra; do
  cp "$SRC/$f" "$DIR/.$f.new.$$" || die "cannot write to $DIR. Remedy: pass --dir with a folder you can write to."
  chmod 755 "$DIR/.$f.new.$$"
  mv -f "$DIR/.$f.new.$$" "$DIR/$f"
done
for f in $NOTICES; do
  if [ -f "$SRC/$f" ]; then cp "$SRC/$f" "$DIR/$f" 2>/dev/null || true; fi
done

SHOWN="$("$DIR/astra" --version 2>/dev/null | sed 's/^astra //' || true)"
[ -n "$SHOWN" ] || SHOWN="(version not read: run $DIR/astra --version)"
printf 'installed astra %s to %s\n' "$SHOWN" "$DIR"
case ":$PATH:" in
  *":$DIR:"*) ;;
  *) printf 'note: %s is not on your PATH. Add it, for example: export PATH="%s:$PATH"\n' "$DIR" "$DIR" ;;
esac
