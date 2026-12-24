#!/bin/sh
# Installs the standalone `astra` program (and its validator) for Linux and macOS.
#
#   curl -fsSL https://github.com/Attentionform/astra/releases/latest/download/install.sh | sh
#   sh install.sh [--version <x.y.z>] [--dir <folder>] [--uninstall]
#                 [--assistants <names|all|none>] [--allowed-dir <folder>] [--no-skill] [--no-mcp] [--yes] [--no-setup]
#
# The program and `ooxml-validator` go into one folder (default ~/.local/bin; the validator is found beside the program). The script downloads
# SHA256SUMS and the archive, checks the checksum, and only then replaces the installed files. Running it again upgrades. It needs no root.
# Then it runs `astra setup`, which asks which AI assistants to connect (skill and MCP server) and which folder they may use; without a
# terminal, or with --no-setup, it changes no assistant. --uninstall takes out what setup put in, and the program. Options may also come from
# the environment:
#   ASTRA_VERSION       version to install (default: the latest release)
#   ASTRA_INSTALL_DIR   folder to install into
#   ASTRA_DOWNLOAD_BASE where releases are (default https://github.com/Attentionform/astra/releases). It has the layout of GitHub releases:
#                       <base>/latest/download/<file> and <base>/download/v<version>/<file>. A file:// URL works.
set -eu

# The licence files that the release carries are kept in the folder astra-licenses beside the program: the program folder is shared with other tools.
NOTICES="LICENSE NOTICE THIRD_PARTY_NOTICES.md BUN-NOTICES.md LGPL-2.0.txt LGPL-2.1.txt BUNDLED-NOTICES.txt DOTNET-LICENSE.TXT THIRD-PARTY-NOTICES.TXT"

BASE="${ASTRA_DOWNLOAD_BASE:-https://github.com/Attentionform/astra/releases}"
# What is fetched from here is run, so plain HTTP, which anyone on the way can change, is refused (as `astra update` does).
case "$BASE" in
  https://*|file://*|http://127.0.0.1[:/]*|http://localhost[:/]*) ;;
  *) echo "install.sh: ASTRA_DOWNLOAD_BASE must be an https:// or file:// address, not \"$BASE\"" >&2; exit 2 ;;
esac
VERSION="${ASTRA_VERSION:-}"
DIR="${ASTRA_INSTALL_DIR:-$HOME/.local/bin}"
UNINSTALL=0
SETUP=1
# Options passed on to `astra setup`, one per line, so that a folder with spaces stays one word.
SETUP_ARGS=""
NL='
'
add_setup() { SETUP_ARGS="$SETUP_ARGS${SETUP_ARGS:+$NL}$1"; }
# A value with a line break would reach setup as two words.
one_line() { case "$1" in *"$NL"*) die "$2 takes one line." ;; esac; }

die() {
  printf 'install.sh: %s\n' "$1" >&2
  exit 1
}

while [ $# -gt 0 ]; do
  case "$1" in
    --version) [ $# -ge 2 ] || die "--version needs a value. Remedy: --version 0.6.0"; VERSION="$2"; shift 2 ;;
    --version=*) VERSION="${1#--version=}"; shift ;;
    --dir) [ $# -ge 2 ] || die "--dir needs a value. Remedy: --dir \$HOME/bin"; DIR="$2"; shift 2 ;;
    --dir=*) DIR="${1#--dir=}"; shift ;;
    --uninstall) UNINSTALL=1; shift ;;
    --no-setup) SETUP=0; shift ;;
    --no-skill|--no-mcp|--yes) add_setup "$1"; shift ;;
    # An empty word would be lost on the way to setup, which would then read the next option as the value.
    --assistants|--allowed-dir) [ -n "${2:-}" ] || die "$1 needs a value."; one_line "$2" "$1"; add_setup "$1"; add_setup "$2"; shift 2 ;;
    --assistants=?*|--allowed-dir=?*) one_line "$1" "${1%%=*}"; add_setup "$1"; shift ;;
    --assistants=|--allowed-dir=) die "${1%=} needs a value." ;;
    -h|--help) sed -n '2,20p' "$0" | sed 's/^# \{0,1\}//'; exit 0 ;;
    *) die "unknown option '$1'. Remedy: see --help." ;;
  esac
done

if [ "$UNINSTALL" = 1 ]; then
  # What setup put into the assistants goes first: it needs the program.
  if [ -x "$DIR/astra" ]; then "$DIR/astra" setup --remove || printf 'note: some assistant settings were not changed (see above)\n'; fi
  for f in astra ooxml-validator; do
    if [ -e "$DIR/$f" ]; then rm -f "$DIR/$f"; printf 'removed %s\n' "$DIR/$f"; fi
  done
  for f in $NOTICES; do rm -f "$DIR/astra-licenses/$f"; done
  rmdir "$DIR/astra-licenses" 2>/dev/null || true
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
  one_line "$VERSION" --version
  printf '%s\n' "$VERSION" | grep -Eq '^[0-9]+\.[0-9]+\.[0-9]+$' || die "'$VERSION' is not a version. Remedy: use a form like 0.6.0."
  URL="$BASE/download/v$VERSION"
else
  URL="$BASE/latest/download"
fi

TMP="$(mktemp -d "${TMPDIR:-/tmp}/astra-install.XXXXXX")" || die "cannot make a temporary folder"
trap 'rm -rf "$TMP"' EXIT INT TERM

fetch "$URL/SHA256SUMS" "$TMP/SHA256SUMS" || die "cannot download $URL/SHA256SUMS. Remedy: check the network and the version."
LINE="$(grep -E "^[0-9a-fA-F]{64}  astra-[0-9][^ /]*-$TARGET\.tar\.gz\$" "$TMP/SHA256SUMS" | head -n 1 || true)"
[ -n "$LINE" ] || die "this release has no build for $TARGET."
WANT="${LINE%%  *}"
ARCHIVE="${LINE#*  }"

fetch "$URL/$ARCHIVE" "$TMP/$ARCHIVE" || die "cannot download $URL/$ARCHIVE."
GOT="$(sha256 "$TMP/$ARCHIVE")"
[ "$GOT" = "$(printf '%s' "$WANT" | tr 'A-F' 'a-f')" ] || die "checksum mismatch for $ARCHIVE (expected $WANT, got $GOT). Nothing was installed."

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
mkdir -p "$DIR/astra-licenses" || die "cannot make $DIR/astra-licenses."
for f in $NOTICES; do
  if [ -f "$SRC/$f" ]; then cp "$SRC/$f" "$DIR/astra-licenses/$f" || die "cannot write the licence files to $DIR/astra-licenses."; fi
done

SHOWN="$("$DIR/astra" --version 2>/dev/null | sed 's/^astra //' || true)"
[ -n "$SHOWN" ] || SHOWN="(version not read: run $DIR/astra --version)"
printf 'installed astra %s to %s\n' "$SHOWN" "$DIR"
case ":$PATH:" in
  *":$DIR:"*) ;;
  *) printf 'note: %s is not on your PATH. Add it, for example: export PATH="%s:$PATH"\n' "$DIR" "$DIR" ;;
esac

[ "$SETUP" = 1 ] || exit 0
# The arguments become "$@" again, split at the line ends only.
OLD_IFS="$IFS"
IFS="$NL"
set -f
# shellcheck disable=SC2086
set -- $SETUP_ARGS
set +f
IFS="$OLD_IFS"
# Under `curl ... | sh` the standard input is the script itself, so the questions are read from the terminal.
if [ -t 0 ]; then
  "$DIR/astra" setup "$@" || printf 'note: astra is installed, but setup was not complete. Run it again: %s/astra setup\n' "$DIR"
elif [ $# -gt 0 ]; then
  "$DIR/astra" setup "$@" </dev/null || printf 'note: astra is installed, but setup was not complete. Run: %s/astra setup\n' "$DIR"
elif (: </dev/tty) 2>/dev/null; then
  "$DIR/astra" setup </dev/tty || printf 'note: astra is installed, but setup was not complete. Run it again: %s/astra setup\n' "$DIR"
else
  printf 'to connect your AI assistants, run: %s/astra setup\n' "$DIR"
fi
