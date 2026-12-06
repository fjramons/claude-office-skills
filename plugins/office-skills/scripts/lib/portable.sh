# shellcheck shell=bash
# Portable helpers shared by the office-skills scripts (Linux and macOS, bash >= 3.2).
# Source it:  . "$(dirname "${BASH_SOURCE[0]}")/../../../scripts/lib/portable.sh"

# have CMD -> true if CMD is on PATH
have() { command -v "$1" >/dev/null 2>&1; }

# abspath PATH -> absolute, normalised path; the path does not need to exist
# (replacement for GNU `realpath -m` / `readlink -f`, which BSD/macOS lack or differ on).
abspath() {
  local p=$1 out="" part
  [[ $p == /* ]] || p="$PWD/$p"
  local IFS=/
  local -a parts stack=()
  read -r -a parts <<< "$p"
  for part in "${parts[@]}"; do
    case $part in
      ""|.) ;;
      ..) [[ ${#stack[@]} -gt 0 ]] && unset "stack[$((${#stack[@]}-1))]" ;;
      *) stack+=("$part") ;;
    esac
  done
  for part in "${stack[@]}"; do out="$out/$part"; done
  printf '%s\n' "${out:-/}"
}

# resolve PATH -> absolute path with symlinks resolved when the path exists
resolve() {
  local p; p=$(abspath "$1")
  if [[ -e $p ]]; then (cd -P "$(dirname "$p")" 2>/dev/null && printf '%s/%s\n' "$(pwd -P)" "$(basename "$p")") || printf '%s\n' "$p"
  else printf '%s\n' "$p"; fi
}

# lower STRING -> lowercase (bash 3.2 has no ${x,,})
lower() { printf '%s' "$1" | tr '[:upper:]' '[:lower:]'; }

# detach LOGFILE CMD... -> run CMD fully detached from this shell (survives the session).
# Uses setsid when available (Linux); nohup + new process group elsewhere (macOS).
detach() {
  local log=$1; shift
  if have setsid; then
    setsid nohup "$@" >"$log" 2>&1 </dev/null &
  else
    nohup "$@" >"$log" 2>&1 </dev/null &
  fi
  disown 2>/dev/null || true
  printf '%s\n' "$!"
}

# read_lines VAR CMD... -> fill array VAR with the output lines of CMD (bash 3.2 has no mapfile)
read_lines() {
  local __var=$1 __line; shift
  eval "$__var=()"
  while IFS= read -r __line; do eval "$__var+=(\"\$__line\")"; done < <("$@")
}

# os_name -> linux | macos | unsupported
os_name() {
  case "$(uname -s 2>/dev/null)" in
    Linux) echo linux ;;
    Darwin) echo macos ;;
    *) echo unsupported ;;
  esac
}

# file_mtime FILE -> epoch seconds (GNU stat vs BSD stat)
file_mtime() { stat -c %Y "$1" 2>/dev/null || stat -f %m "$1"; }
