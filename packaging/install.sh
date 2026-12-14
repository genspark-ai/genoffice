#!/bin/sh
# OneDesk bootstrap installer — no prerequisites beyond curl and a POSIX sh.
#
#   curl -fsSL https://atomgit.com/futuremeng/OneDesk/releases/download/latest/install.sh | sh
#
# On a machine with no OneDesk there is no `onedesk` command yet, so this
# script carries the smallest possible copy of the install logic (the CLI's
# `onedesk install` shares the same feed resolution for everything after this
# one run): resolve the rolling AtomGit update feed for THIS machine's
# platform and architecture, download the installer, put the app in place,
# link `onedesk` into the PATH, then self-check with the fresh CLI.
#
#   --check   resolve the feed and print what it would do; download nothing
#   ONEDESK_FEED_URL=<base>   read a mirror instead of the AtomGit default
#
# Windows: no shell needed — download the .exe from the same release and run
# it (double-click, or `Start-Process .\OneDesk-Setup.exe -ArgumentList /S`);
# the installer puts onedesk.cmd on the user PATH itself.
set -eu

FEED_BASE="${ONEDESK_FEED_URL:-https://atomgit.com/futuremeng/OneDesk/releases/download/latest}"
FEED_BASE="$(printf '%s' "$FEED_BASE" | sed 's:/*$::')"
CHECK=0
for arg in "$@"; do
  [ "$arg" = "--check" ] && CHECK=1
done

say() { printf '%s\n' "$*"; }
die() { printf 'onedesk install.sh: %s\n' "$*" >&2; exit 1; }

if [ "$CHECK" != 1 ]; then
  command -v curl >/dev/null 2>&1 || die "curl is required (the system one works)"
fi

os="$(uname -s)"
arch="$(uname -m)"
case "$os" in
  Darwin) channel=latest-mac.yml ;;
  Linux)  channel=latest-linux.yml ;;
  *) die "unsupported platform: $os (Windows: run the .exe installer from the release page)" ;;
esac
case "$arch" in
  arm64|aarch64) arch=arm64 ;;
  x86_64|amd64)  arch=x64 ;;
  *) die "unsupported architecture: $arch" ;;
esac

say "==> resolving the update feed ($FEED_BASE/$channel)"
yml="$(curl -fsSL "$FEED_BASE/$channel" 2>/dev/null)" || die "could not fetch $FEED_BASE/$channel"
version="$(printf '%s\n' "$yml" | sed -n 's/^version:[[:space:]]*//p' | head -1)"
[ -n "$version" ] || die "the feed at $FEED_BASE/$channel carries no version"

# the feed lists files as `- url: <name>` (the rolling feed's copies point at
# absolute tag-directory URLs); match on the end of the line, which works for
# both, and download from the absolute URL when served as one
urls="$(printf '%s\n' "$yml" | sed -n 's/^[[:space:]]*-[[:space:]]*url:[[:space:]]*\(.*\)[[:space:]]*$/\1/p')"
url=""
name=""
case "$os" in
  Darwin)
    if [ "$arch" = arm64 ]; then
      url="$(printf '%s\n' "$urls" | grep -E -- '-arm64\.dmg$' | head -1 || true)"
    fi
    if [ -z "$url" ]; then
      url="$(printf '%s\n' "$urls" | grep -E '\.dmg$' | grep -vE -- '-(arm64|universal)\.dmg$' | head -1 || true)"
    fi
    if [ -z "$url" ]; then
      url="$(printf '%s\n' "$urls" | grep -E -- '-(arm64|universal)\.dmg$' | head -1 || true)"
    fi
    [ -n "$url" ] || die "the $channel feed lists no dmg for $os/$arch"
    name="$(printf '%s' "$url" | sed 's:.*::')"
    ;;
  Linux)
    url="$(printf '%s\n' "$urls" | grep -E '\.deb$' | head -1 || true)"
    if [ -z "$url" ]; then
      url="$(printf '%s\n' "$urls" | grep -E '\.AppImage$' | head -1 || true)"
    fi
    [ -n "$url" ] || die "the $channel feed lists no installer for $os/$arch"
    name="$(printf '%s' "$url" | sed 's:.*::')"
    ;;
esac
[ "$CHECK" != 1 ] || { say "    would download and install: $url"; say "    (check only — nothing was written)"; exit 0; }
sha512="$(printf '%s\n' "$yml" | grep -A2 -F -- "- url: $url" | sed -n 's/^[[:space:]]*sha512:[[:space:]]*//p' | head -1)"

say "==> OneDesk $version ($os/$arch): $name"

tmp="$(mktemp -d "${TMPDIR:-/tmp}/onedesk-bootstrap.XXXXXX")"
trap 'rm -rf "$tmp"' EXIT INT TERM
case "$url" in
  http*) dl="$url" ;;
  *) dl="$FEED_BASE/$url" ;;
esac
file="$tmp/$name"
say "==> downloading"
curl -fL --retry 3 -o "$file" "$dl" || die "download of $name failed"

if [ -n "$sha512" ] && command -v openssl >/dev/null 2>&1; then
  actual="$(openssl dgst -sha512 -binary "$file" | openssl base64 -A)"
  [ "$actual" = "$sha512" ] || die "the downloaded file does not match the feed's sha512"
fi

say "==> installing the app"
launcher=""
switch_name="$name"
case "$os" in
  Darwin)
    plist="$(hdiutil attach "$file" -nobrowse -plist)" || die "hdiutil could not mount the dmg"
    mount="$(printf '%s' "$plist" | grep -o '<string>/Volumes/[^<]*' | head -1 | sed 's/^<string>//')"
    [ -n "$mount" ] || die "the dmg mounted but carries no volume"
    [ -d "$mount/OneDesk.app" ] || die "the dmg carries no OneDesk.app"
    target=/Applications
    if [ ! -w /Applications ]; then
      target="$HOME/Applications"
      mkdir -p "$target"
    fi
    ditto "$mount/OneDesk.app" "$target/OneDesk.app" || die "copying OneDesk.app to $target failed"
    hdiutil detach "$mount" -quiet || true
    launcher="$target/OneDesk.app/Contents/Resources/cli/onedesk"
    ;;
  Linux)
    case "$name" in
      *.deb)
        if command -v dpkg >/dev/null 2>&1; then
          dpkg -i "$file" 2>/dev/null || apt-get install -y "$file" 2>/dev/null || \
            { [ "$(id -u)" = 0 ] || command -v sudo >/dev/null 2>&1; sudo dpkg -i "$file"; } || \
            die "dpkg and apt-get both failed; run: sudo dpkg -i $switch_name"
          launcher=/usr/bin/onedesk
        else
          # rpm-based: dnf/yum resolve the same local file
          (command -v dnf >/dev/null 2>&1 && dnf install -y "$file") || \
          (command -v yum >/dev/null 2>&1 && yum install -y "$file") || die "no package manager for the .deb"
          launcher=/usr/bin/onedesk
        fi
        ;;
      *.AppImage)
        dir=/usr/local/bin
        [ -w /usr/local/bin ] || dir="$HOME/.local/bin"
        mkdir -p "$dir"
        install -m 755 "$file" "$dir/OneDesk.AppImage" || die "could not place the AppImage in $dir"
        say "    AppImage at $dir/OneDesk.AppImage; its first launch links onedesk into /usr/local/bin"
        ;;
      *) die "unhandled installer: $name" ;;
    esac
    ;;
esac

say "==> putting onedesk on the PATH"
if [ -n "$launcher" ] && [ -x "$launcher" ]; then
  for dir in /usr/local/bin "$HOME/.local/bin"; do
    [ -w "$dir" ] || continue
    ln -sf "$launcher" "$dir/onedesk" 2>/dev/null && say "    linked $dir/onedesk -> $launcher" && break
  done
fi

say "==> self-check"
onedesk_cmd=""
command -v onedesk >/dev/null 2>&1 && onedesk_cmd=onedesk
[ -n "$onedesk_cmd" ] || [ -n "$launcher" ] && [ -x "$launcher" ] && onedesk_cmd="$launcher"
if [ -n "$onedesk_cmd" ]; then
  "$onedesk_cmd" --version
  "$onedesk_cmd" doctor --json 2>/dev/null || "$onedesk_cmd" capabilities --json || \
    say "    (self-check skipped: the CLI did not answer; see: $onedesk_cmd capabilities)"
else
  say "    onedesk is not on the PATH yet; it links itself on the app's first launch"
fi

say ""
say "OneDesk $version installed. Next: configure AI (see the onedesk skill)"
say "  onedesk config apply <settings.json>   # provider + model + apiKey"
say "  onedesk doctor --json                  # prove it works"