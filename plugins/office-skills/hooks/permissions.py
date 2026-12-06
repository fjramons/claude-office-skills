#!/usr/bin/env python3
"""PreToolUse hook: auto-approve a few READ-ONLY commands of this plugin.

Allowed without a prompt (exact shape, single command, no shell operators):
  <plugin>/scripts/env_detect [app]
  <plugin>/scripts/office-config path|show|get KEY [DEFAULT]|setup-status SKILL|learnings-path
  <plugin>/scripts/open_guard FILE
  <plugin>/skills/office-convert/scripts/docbuilder.sh check|path
  <plugin>/skills/<skill>/scripts/check
  [uv run [-q] --script] <plugin>/skills/word/scripts/docx_ops.py dump FILE [--json]
  [uv run [-q] --script] <plugin>/skills/slides/scripts/pptx_ops.py dump FILE [--json]
  [uv run [-q] --script] <plugin>/skills/slides/scripts/images.py credits DIR
  [uv run [-q] --script] <plugin>/skills/sheets/scripts/xlsx_ops.py dump FILE [--json] [--sheet NAME] [--rows N]
  [uv run [-q] --script] <plugin>/skills/sheets/scripts/tables_extract.py FILE --list
  [uv run [-q] --script] <plugin>/skills/pdf/scripts/pdf_ops.py info FILE [--json] | form FILE | audit FILE

Everything else (renders, conversions, edits, installs, downloads, MCP writes) gets no decision
from this hook, so Claude Code's normal permission flow applies. A user's deny/ask rules
always win over this hook.
"""
import json
import os
import shlex
import sys

OPERATORS = set(";&|`<>\n\r") | {"$("}
SKILLS = ("office-convert", "word", "sheets", "slides", "pdf")


def dump_options(opts) -> bool:
    """xlsx_ops dump flags: --json, --sheet NAME, --rows N (each at most once)."""
    seen, i = set(), 0
    while i < len(opts):
        o = opts[i]
        if o in seen:
            return False
        seen.add(o)
        if o == "--json":
            i += 1
        elif o in ("--sheet", "--rows") and i + 1 < len(opts) and not opts[i + 1].startswith("-"):
            if o == "--rows" and not opts[i + 1].isdigit():
                return False
            i += 2
        else:
            return False
    return True


def real(p: str) -> str:
    return os.path.realpath(os.path.expanduser(p))


def decide(cmd: str, root: str) -> str | None:
    if any(op in cmd for op in OPERATORS):
        return None
    try:
        argv = shlex.split(cmd)
    except ValueError:
        return None
    if not argv:
        return None
    # allow `uv run [-q] --script` and an explicit interpreter in front of our own scripts
    if argv[:2] == ["uv", "run"]:
        rest = argv[2:]
        if rest[:1] == ["-q"]:
            rest = rest[1:]
        if rest[:1] != ["--script"] or len(rest) < 2:
            return None
        argv = rest[1:]
    elif argv[0] in ("python3", "bash") and len(argv) >= 2:
        argv = argv[1:]
        if argv and argv[0] == "-I":
            argv = argv[1:]
        if not argv:
            return None
    first = real(argv[0])
    p = lambda rel: real(os.path.join(root, rel))
    sub = argv[1:]
    if first == p("scripts/env_detect") and len(sub) <= 1:
        return "env_detect is read-only"
    if first == p("scripts/office-config") and sub:
        if sub in (["path"], ["show"], ["learnings-path"]) or (sub[0] == "get" and len(sub) in (2, 3)) \
                or (sub[0] == "setup-status" and len(sub) == 2):
            return "office-config read-only query"
    if first == p("scripts/open_guard") and len(sub) == 1:
        return "open_guard only reads process and lock information"
    if first == p("skills/office-convert/scripts/docbuilder.sh") and sub in (["check"], ["path"]):
        return "docbuilder.sh check/path is read-only (at most one cached version query)"
    if first == p("skills/word/scripts/docx_ops.py") and sub[:1] == ["dump"] \
            and (len(sub) == 2 or (len(sub) == 3 and sub[2] == "--json")):
        return "docx_ops.py dump only reads the document"
    if first == p("skills/slides/scripts/pptx_ops.py") and sub[:1] == ["dump"] \
            and (len(sub) == 2 or (len(sub) == 3 and sub[2] == "--json")):
        return "pptx_ops.py dump only reads the deck"
    if first == p("skills/slides/scripts/images.py") and sub[:1] == ["credits"] and len(sub) == 2:
        return "images.py credits only reads credits.json"
    if first == p("skills/sheets/scripts/xlsx_ops.py") and sub[:1] == ["dump"] and len(sub) >= 2 \
            and dump_options(sub[2:]):
        return "xlsx_ops.py dump only reads the workbook"
    if first == p("skills/sheets/scripts/tables_extract.py") and len(sub) == 2 and sub[1] == "--list":
        return "tables_extract.py --list only reads the file"
    if first == p("skills/pdf/scripts/pdf_ops.py") and (
            (sub[:1] == ["info"] and len(sub) in (2, 3) and sub[2:] in ([], ["--json"]))
            or (sub[:1] in (["form"], ["audit"]) and len(sub) == 2)):
        return "pdf_ops.py info/form/audit only read the file (PdfCraft works on a staged copy)"
    for s in SKILLS:
        if first == p(f"skills/{s}/scripts/check") and not sub:
            return f"{s} check is read-only"
    return None


def main() -> int:
    root = sys.argv[1] if len(sys.argv) > 1 else os.environ.get("CLAUDE_PLUGIN_ROOT", "")
    try:
        data = json.load(sys.stdin)
    except ValueError:
        return 0
    if data.get("tool_name") != "Bash" or not root:
        return 0
    reason = decide(str((data.get("tool_input") or {}).get("command", "")).strip(), root)
    if reason:
        print(json.dumps({"hookSpecificOutput": {
            "hookEventName": "PreToolUse",
            "permissionDecision": "allow",
            "permissionDecisionReason": f"office-skills: {reason}"}}))
    return 0


if __name__ == "__main__":
    sys.exit(main())
