#!/usr/bin/env bash
# docbuilder.sh - install, update and locate ONLYOFFICE Document Builder (the `docbuilder` CLI),
# with SHA-256 verification and a throttled update check. Two channels:
#   free   (default) newest release below 8.3 from ONLYOFFICE's apt repository (.deb unpacked in the
#          user's folder, no root). Releases from 8.3 on stamp an "Unregistered Version" watermark
#          on every saved document unless a commercial licence is installed. Linux only.
#   latest newest GitHub release (watermarked without a licence); Linux and macOS.
#
# Usage:
#   docbuilder.sh check [--force]   report installed/latest version (network at most every
#                                   OFFICE_UPDATE_CHECK_DAYS days unless --force)
#   docbuilder.sh plan              what install/update would download (name, size, url) - no download
#   docbuilder.sh install|update    download, verify, unpack and switch atomically
#   docbuilder.sh path              print the docbuilder executable path
#
# Config (env or ~/.config/claude-office-skills/config.env, KEY=VALUE lines, never sourced):
#   OFFICE_DOCBUILDER_DIR     install folder   (default ~/.local/opt/onlyoffice-documentbuilder)
#   OFFICE_BIN_DIR            symlink folder   (default ~/.local/bin)
#   OFFICE_UPDATE_CHECK_DAYS  days between update checks (default 30; 0 = always)
#   OFFICE_DOCBUILDER_CHANNEL free | latest (default free)
#
# Output: last line `RESULT_OK {json}`; `check` also prints `STATUS ok|degraded|missing`.
# Exit codes: 0 ok, 1 failed, 2 usage, 5 not installed (check/path).
set -u
LC_ALL=C; export LC_ALL
ME="docbuilder.sh"
REPO="ONLYOFFICE/DocumentBuilder"
API="https://api.github.com/repos/$REPO/releases/latest"

err()  { printf '[%s] ERROR: %s\n' "$ME" "$*" >&2; }
warn() { printf '[%s] WARNING: %s\n' "$ME" "$*" >&2; }
have() { command -v "$1" >/dev/null 2>&1; }

SKILL_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
PLUGIN_DIR="$(cd "$SKILL_DIR/../.." && pwd)"
# shellcheck source=../../../scripts/lib/config.sh
. "$PLUGIN_DIR/scripts/lib/config.sh"   # cfg KEY DEFAULT: env > config.env (parsed, never sourced) > default
expand() { case "$1" in "~"/*) printf '%s' "$HOME/${1#~/}";; *) printf '%s' "$1";; esac; }

DIR="$(expand "$(cfg OFFICE_DOCBUILDER_DIR "$HOME/.local/opt/onlyoffice-documentbuilder")")"
BIN_DIR="$(expand "$(cfg OFFICE_BIN_DIR "$HOME/.local/bin")")"
DAYS="$(cfg OFFICE_UPDATE_CHECK_DAYS 30)"
STATE_DIR="${XDG_STATE_HOME:-$HOME/.local/state}/claude-office-skills"
CHANNEL="$(cfg OFFICE_DOCBUILDER_CHANNEL free)"
STATE="$STATE_DIR/docbuilder-$CHANNEL.json"
DEB_REPO="https://download.onlyoffice.com/repo/debian"
FREE_BELOW="8.3"
UA="claude-office-skills (docbuilder.sh)"

asset_pattern() {
  local os arch
  os="$(uname -s)"; arch="$(uname -m)"
  case "$os/$arch" in
    Linux/x86_64)  echo "linux-x86_64.tar.xz";;
    Linux/aarch64|Linux/arm64) echo "linux-aarch64.tar.xz";;
    Darwin/arm64)  echo "macos-arm64.tar.xz";;
    Darwin/x86_64) echo "macos-x86_64.tar.xz";;
    *) return 1;;
  esac
}

installed_version() { [ -f "$DIR/current/.release" ] && head -n 1 "$DIR/current/.release" || true; }
installed_channel() { [ -f "$DIR/current/.release" ] && sed -n 2p "$DIR/current/.release" || true; }

find_exe() {
  local d="$DIR/current"
  [ -d "$d" ] || return 1
  # trailing slash: descend into the `current` symlink
  find "$d/" -type f -name docbuilder -perm -u+x 2>/dev/null | head -n 1
}

fetch_github() { # writes STATE: {"tag","name","size","url","digest","checked"}
  have curl || { err "curl not found"; return 1; }
  have python3 || { err "python3 not found"; return 1; }
  local pat json
  pat="$(asset_pattern)" || { err "no Document Builder build for $(uname -s)/$(uname -m)"; return 1; }
  json="$(curl -fsSL --max-time 30 -H 'Accept: application/vnd.github+json' "$API")" || { err "cannot reach GitHub releases"; return 1; }
  mkdir -p "$STATE_DIR"
  printf '%s' "$json" | python3 -I -c '
import json, sys, time
pat = sys.argv[1]
d = json.load(sys.stdin)
a = next((x for x in d.get("assets", []) if x["name"].endswith(pat)), None)
if a is None:
    sys.exit("no asset matching " + pat)
print(json.dumps({"tag": d["tag_name"], "published": d.get("published_at"), "name": a["name"], "size": a["size"],
                  "url": a["browser_download_url"], "digest": a.get("digest") or "", "checked": int(time.time())}))
' "$pat" > "$STATE.tmp" && mv "$STATE.tmp" "$STATE"
}

fetch_free() { # newest version below FREE_BELOW from the apt index; digest from the index
  have curl || { err "curl not found"; return 1; }
  have python3 || { err "python3 not found"; return 1; }
  [ "$(uname -s)" = Linux ] || { err "the free channel is Linux only (set OFFICE_DOCBUILDER_CHANNEL=latest)"; return 1; }
  local arch idx
  case "$(uname -m)" in x86_64) arch=amd64;; aarch64|arm64) arch=arm64;; *) err "unsupported CPU $(uname -m)"; return 1;; esac
  idx="$(curl -fsSL --max-time 60 -A "$UA" "$DEB_REPO/dists/squeeze/main/binary-$arch/Packages")" || { err "cannot reach the ONLYOFFICE apt repository"; return 1; }
  mkdir -p "$STATE_DIR"
  printf '%s' "$idx" | python3 -I -c '
import json, re, sys, time
below = tuple(int(x) for x in sys.argv[1].split("."))
repo = sys.argv[2]
best = None
for block in sys.stdin.read().split("\n\n"):
    f = dict(re.findall(r"^([A-Za-z0-9-]+): (.*)$", block, re.M))
    if f.get("Package") != "onlyoffice-documentbuilder":
        continue
    nums = tuple(int(x) for x in re.findall(r"\d+", f["Version"])[:4])
    if nums[:len(below)] >= below:
        continue
    if best is None or nums > best[0]:
        best = (nums, f)
if best is None:
    sys.exit("no free release in the repository")
f = best[1]
up = f["Version"].split("-")[0]
print(json.dumps({"tag": "v" + up, "published": None, "name": f["Filename"].rsplit("/", 1)[-1], "size": int(f["Size"]),
                  "url": repo + "/" + f["Filename"], "digest": "sha256:" + f["SHA256"], "checked": int(time.time())}))
' "$FREE_BELOW" "$DEB_REPO" > "$STATE.tmp" && mv "$STATE.tmp" "$STATE"
}

fetch_latest() {
  case "$CHANNEL" in
    free) fetch_free;;
    latest) fetch_github;;
    *) err "unknown OFFICE_DOCBUILDER_CHANNEL: $CHANNEL (free|latest)"; return 2;;
  esac
}

unpack() { # unpack ARCHIVE DEST
  case "$1" in
    *.deb)
      if have dpkg-deb; then dpkg-deb -x "$1" "$2"
      else (cd "$2" && ar x "$1" && tar -xf data.tar.* && rm -f data.tar.* control.tar.* debian-binary); fi;;
    *.tar.xz) tar -xJf "$1" -C "$2";;
    *) err "unknown archive type: $1"; return 1;;
  esac
}

state_get() { python3 -I -c 'import json,sys; print(json.load(open(sys.argv[1])).get(sys.argv[2], ""))' "$STATE" "$1"; }

state_fresh() {
  [ -f "$STATE" ] || return 1
  [ "$DAYS" = "0" ] && return 1
  local checked now
  checked="$(state_get checked)"; now="$(date +%s)"
  [ -n "$checked" ] && [ $((now - checked)) -lt $((DAYS * 86400)) ]
}

ver_lt() { # ver_lt A B -> true when A < B (tags like v10.0.0)
  [ "$1" = "$2" ] && return 1
  [ "$(printf '%s\n%s\n' "${1#v}" "${2#v}" | sort -V | head -n 1)" = "${1#v}" ]
}

cmd_check() {
  local force="${1:-}" inst exe latest net="cached"
  inst="$(installed_version)"; exe="$(find_exe || true)"
  if [ "$force" = "--force" ] || ! state_fresh; then
    if fetch_latest; then net="fresh"; else net="failed"; fi
  fi
  latest="$( [ -f "$STATE" ] && state_get tag || true )"
  local update=false status=ok
  if [ -z "$inst" ] || [ -z "$exe" ]; then status=missing
  elif [ "$(installed_channel)" != "$CHANNEL" ]; then update=true; status=degraded
  elif [ -n "$latest" ] && ver_lt "$inst" "$latest"; then update=true; status=degraded; fi
  printf 'STATUS %s\n' "$status"
  printf 'RESULT_OK {"installed":"%s","latest":"%s","update_available":%s,"path":"%s","check":"%s","check_every_days":%s,"channel":"%s"}\n' \
    "$inst" "$latest" "$update" "$exe" "$net" "$DAYS" "$CHANNEL"
  [ "$status" = missing ] && return 5
  return 0
}

cmd_plan() {
  fetch_latest || return 1
  printf 'RESULT_OK {"installed":"%s","tag":"%s","name":"%s","size":%s,"url":"%s","digest":"%s","into":"%s"}\n' \
    "$(installed_version)" "$(state_get tag)" "$(state_get name)" "$(state_get size)" "$(state_get url)" "$(state_get digest)" "$DIR"
}

cmd_install() {
  fetch_latest || return 1
  local tag name url digest inst tmp got
  tag="$(state_get tag)"; name="$(state_get name)"; url="$(state_get url)"; digest="$(state_get digest)"
  inst="$(installed_version)"
  if [ -n "$inst" ] && [ "$(installed_channel)" = "$CHANNEL" ] && ! ver_lt "$inst" "$tag" && [ -n "$(find_exe || true)" ]; then
    [ -x "$BIN_DIR/docbuilder" ] || { mkdir -p "$BIN_DIR"; write_launcher "$(find_exe)"; }
    printf 'RESULT_OK {"installed":"%s","action":"none","reason":"already latest","link":"%s"}\n' "$inst" "$BIN_DIR/docbuilder"; return 0
  fi
  [ -n "$digest" ] || { err "the release publishes no SHA-256 digest; refusing an unverified download"; return 1; }
  mkdir -p "$DIR" "$BIN_DIR"
  tmp="$(mktemp -d "$DIR/.dl.XXXXXX")" || return 1
  trap 'rm -rf "$tmp"' RETURN
  curl -fL --max-time 1800 --retry 2 -A "$UA" -o "$tmp/$name" "$url" || { err "download failed"; return 1; }
  if have sha256sum; then got="$(sha256sum "$tmp/$name" | cut -d' ' -f1)"; else got="$(shasum -a 256 "$tmp/$name" | cut -d' ' -f1)"; fi
  [ "sha256:$got" = "$digest" ] || { err "checksum mismatch (got sha256:$got, expected $digest)"; return 1; }
  mkdir -p "$tmp/x"
  unpack "$tmp/$name" "$tmp/x" || { err "cannot unpack $name"; return 1; }
  printf '%s\n%s\n' "$tag" "$CHANNEL" > "$tmp/x/.release"
  rm -rf "$DIR/$tag"; mv "$tmp/x" "$DIR/$tag"
  ln -sfn "$tag" "$DIR/current.new" && mv -T "$DIR/current.new" "$DIR/current" 2>/dev/null || { rm -f "$DIR/current"; ln -s "$tag" "$DIR/current"; }
  local exe; exe="$(find_exe)" || true
  [ -n "$exe" ] || { err "no docbuilder executable inside $name"; return 1; }
  write_launcher "$exe"
  # keep the previous version for rollback, drop older ones
  if [ -n "$inst" ] && [ "$inst" != "$tag" ]; then
    for old in "$DIR"/v*; do
      [ -d "$old" ] || continue
      case "$(basename "$old")" in "$tag") ;; "$inst") [ "$(sed -n 2p "$old/.release" 2>/dev/null)" = "$CHANNEL" ] || rm -rf "$old";; *) rm -rf "$old";; esac
    done
  fi
  printf 'RESULT_OK {"installed":"%s","previous":"%s","path":"%s","link":"%s"}\n' "$tag" "$inst" "$exe" "$BIN_DIR/docbuilder"
}

write_launcher() { # the binary needs its folder on the library path; go through `current` so updates switch it
  local exe="$1" rel launcher="$BIN_DIR/docbuilder"
  rel="${exe#"$DIR"/current/}"
  case "$rel" in /*) rel="${exe#"$DIR"/*/}";; esac
  rm -f "$launcher"
  cat > "$launcher" <<EOF
#!/bin/sh
# ONLYOFFICE Document Builder launcher written by docbuilder.sh (claude-office-skills)
D="$DIR/current/$(dirname "$rel")"
LD_LIBRARY_PATH="\$D\${LD_LIBRARY_PATH:+:\$LD_LIBRARY_PATH}"
DYLD_LIBRARY_PATH="\$D\${DYLD_LIBRARY_PATH:+:\$DYLD_LIBRARY_PATH}"
export LD_LIBRARY_PATH DYLD_LIBRARY_PATH
exec "\$D/docbuilder" "\$@"
EOF
  chmod +x "$launcher"
}

cmd_path() {
  local exe; exe="$(find_exe || true)"
  [ -n "$exe" ] || { err "Document Builder is not installed (run: $ME install)"; return 5; }
  printf '%s\n' "$exe"
}

case "${1:-}" in
  check) shift; cmd_check "${1:-}";;
  plan) cmd_plan;;
  install|update) cmd_install;;
  path) cmd_path;;
  -h|--help|help) sed -n '2,20p' "$0" | sed 's/^# \{0,1\}//';;
  *) sed -n '2,20p' "$0" | sed 's/^# \{0,1\}//' >&2; exit 2;;
esac
