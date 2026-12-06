#!/usr/bin/env bash
# Privacy scan before publishing: personal paths, names, host names and file metadata.
#   tests/privacy_scan.sh [EXTRA_PATTERN...]
# Extra patterns (your user name, real name, e-mail, employer, host name) are passed on the command
# line so they never have to be written into the repository. Exit 1 if anything is found.
# Can also scan an installed copy: PRIVACY_SCAN_ROOT=/path/to/copy tests/privacy_scan.sh
set -uo pipefail
ROOT="${PRIVACY_SCAN_ROOT:-$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)}"
cd "$ROOT" || exit 2
found=0
pats=(-e '/home/[a-z]' -e '/Users/[a-z]' -e '[^[:alnum:]_.-]/data/' -e '^/data/' -e 'Dropbox' -e 'bash_aliases' -e '~/\.claude/skills'
      -e "$(whoami)" -e "$(hostname)")
for p in "$@"; do pats+=(-e "$p"); done
excl=(--exclude-dir=.git --exclude-dir=validation --exclude-dir=results --exclude=privacy_scan.sh)
# 1) text files
if grep -rIn "${excl[@]}" "${pats[@]}" . ; then found=1; fi
# 2) binary files: printable strings
while IFS= read -r -d '' f; do
  if strings -n 6 "$f" | grep -n "${pats[@]}" >/dev/null; then echo "BINARY $f"; strings -n 6 "$f" | grep "${pats[@]}" | head -3; found=1; fi
done < <(find . -path ./.git -prune -o -type f -print0 | xargs -0 grep -IL . 2>/dev/null | tr '\n' '\0')
# 3) office documents: every XML part (compressed, so step 2 cannot see inside), and authorship
while IFS= read -r -d '' f; do
  out=$(python3 -I - "$f" "$@" <<'PY'
import re, sys, zipfile, getpass, socket
f, extra = sys.argv[1], sys.argv[2:]
pats = [r"/home/[a-z]", r"/Users/[a-z]", r"(?<![\w.-])/data/", "Dropbox", re.escape(getpass.getuser()), re.escape(socket.gethostname())] + extra
try:
    z = zipfile.ZipFile(f)
except zipfile.BadZipFile:
    sys.exit(0)
for n in z.namelist():
    if not n.endswith((".xml", ".rels")):
        continue
    s = z.read(n).decode("utf-8", "replace")
    for p in pats:
        m = re.search(p, s)
        if m:
            print(f"{n}: matches {p!r}")
    if n == "docProps/core.xml":
        for tag in ("dc:creator", "cp:lastModifiedBy"):
            m = re.search(rf"<{tag}>([^<]+)</{tag}>", s)
            if m and m.group(1).strip() not in ("python-docx", "pandoc", "Un-named", ""):
                print(f"{n}: {tag} = {m.group(1)!r}")
PY
)
  if [[ -n $out ]]; then echo "OFFICE-METADATA $f"; echo "$out" | head -5; found=1; fi
done < <(find . -path ./.git -prune -o -type f \( -name '*.docx' -o -name '*.dotx' -o -name '*.xlsx' -o -name '*.xlsm' \
         -o -name '*.pptx' -o -name '*.potx' -o -name '*.odt' -o -name '*.ods' -o -name '*.odp' \) -print0)
# 4) metadata: exiftool if present; SVG absolute-path attributes always
if command -v exiftool >/dev/null; then
  if exiftool -r -q -a -G1 -ext png -ext jpg -ext svg -ext pdf . 2>/dev/null | grep -iE "$(printf '%s|' "$(whoami)" "$(hostname)" '/home/' '/Users/')"'x^' ; then found=1; fi
else
  echo "NOTE exiftool not installed: image/PDF metadata checked with strings only"
fi
while IFS= read -r -d '' f; do
  if grep -nE '(sodipodi:docname|export-filename|absref)=' "$f"; then echo "SVG-METADATA $f"; found=1; fi
done < <(find . -path ./.git -prune -o -name '*.svg' -type f -print0)
# 5) secrets
if command -v gitleaks >/dev/null; then gitleaks detect --no-git --source . --no-banner --redact || found=1
else echo "NOTE gitleaks not installed: secret scan skipped"; fi
[[ $found == 0 ]] && echo "PRIVACY_SCAN_OK" || { echo "PRIVACY_SCAN_FOUND_ISSUES"; exit 1; }
