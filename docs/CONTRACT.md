# Contract shared by all skills in `office-skills`

Every skill in `plugins/office-skills/skills/` follows this contract so the skills can be
ported, maintained and tested the same way.

## Layout

```
plugins/office-skills/
├── .claude-plugin/plugin.json
├── .mcp.json                                     # wordcraft, gridcraft, deckcraft, pdfcraft → scripts/mcp-launch <app>
├── hooks/hooks.json, hooks/permissions.py        # plugin-wide permission hook (read-only commands)
├── references/common.md                          # language, config, first run, open documents, routing, lessons
├── scripts/env_detect                            # environment detection, JSON
├── scripts/office-config                         # config CLI (get/set/setup-status/setup-done/reset/learnings-path)
├── scripts/mcp-launch                            # starts an ArtCraft MCP server confined to folders
├── scripts/oo_render                             # render/convert to a NEW file (x2t > LibreOffice > ArtCraft)
├── scripts/fidelity_check                        # what did an edit lose? (parts, features, render)
├── scripts/open_guard                            # is the file open in another app?
├── scripts/soffice                               # LibreOffice wherever it is (native, macOS app, flatpak)
├── scripts/selftest                              # script-level tests
├── scripts/lib/{portable.sh,config.sh,officeconfig.py}
├── skills/<skill>/{SKILL.md,scripts/,references/,assets/}
└── evals/<skill>-<case>/{prompt.md,case.yaml,graders/,place-files.sh,files/}, evals/_inputs/
```

## Rules for scripts

- **Language:** comments, `--help`, messages and JSON keys in English. Errors start with
  `[<script>] ERROR:`, warnings with `[<script>] WARNING:`. Scripts never translate: Claude relays
  them in the user's language.
- **Machine-readable results:** a final line `RESULT_OK {json}` on success (`RESULT_LOSS {json}`
  for `fidelity_check` when something was lost) and `STATUS ok|degraded|missing` for `check`.
  Exit codes: 0 ok, 1 failed/degraded, 2 usage, 3 waiting for the user (e.g. file open elsewhere),
  4 needs an accepted limitation, 5 application missing.
- **Locating files:** never a personal path. Bash:
  `SKILL_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"`, `PLUGIN_DIR="$(cd "$SKILL_DIR/../.." && pwd)"`,
  then source `"$PLUGIN_DIR/scripts/lib/config.sh"`. Python: `Path(__file__).resolve()`.
- **Paths may contain spaces, commas and accents.** Quote everything.
- **Portability (Linux + macOS):** bash ≥ 3.2 (no `mapfile`, `${x,,}`, `declare -A`), no
  `readlink -f`/`realpath -m`, no `sed -i`, no `stat -c` without a BSD fallback. Force `LC_ALL=C`
  around anything that parses tool output.
- **Configuration:** `cfg KEY DEFAULT` (bash) / `officeconfig.get` (Python). Never `source` the
  file. Allowed keys: `OFFICE_*`, `CONVERT_*`, `WORD_*`, `SHEETS_*`, `SLIDES_*`, `PDF_*`,
  `ACCEPTED_LIMITATIONS_<SKILL>`, `SETUP_DONE_<SKILL>`.
- **Nothing writes inside the plugin folder** at run time (no `__pycache__` either:
  `sys.dont_write_bytecode = True` before importing from `lib/`).
- **Never write to `/tmp` for an app**: Flatpak apps have a private `/tmp`. Temporary folders for
  renders go next to the output (`.render-*`) or under `OFFICE_WORK_DIR`.
- **Never overwrite the input** of a render or conversion; run `open_guard` before writing a
  document that may be open.
- **Applications:** found through `env_detect <app>` (`found`, `kind` flatpak|native|macapp,
  `version`, `run`, app-specific fields), never a hard-coded path.
- **Python with dependencies:** PEP 723 header run with `uv run --script`, with upper bounds.
- **Non-packaged dependencies** (ONLYOFFICE Document Builder): a script with
  `check|plan|install|update|path`, SHA-256 verification, atomic switch, previous version kept,
  throttled update check (`OFFICE_UPDATE_CHECK_DAYS`); downloads only after the user says yes.

## Rules for SKILL.md

- English. Frontmatter `name`, `description` (≤ 1,200 characters; trigger phrases first; a few
  example triggers in Spanish as well as English). Only the frontmatter may contain non-English text.
- Scripts as `"${CLAUDE_SKILL_DIR}/scripts/…"`, shared files as `${CLAUDE_PLUGIN_ROOT}/…`.
- Point to `${CLAUDE_PLUGIN_ROOT}/references/common.md` for language, configuration, first run,
  open documents, routing and lessons; keep only skill-specific details in the SKILL.md.
- Say how the skill works with the built-in `docx`/`xlsx`/`pptx`/`pdf` skills (they generate and
  edit by code and validate OOXML; ours orchestrate the local apps, fidelity and templates).
- No personal paths, names or templates.

## Rules for evals

- `plugins/office-skills/evals/<skill>-<case>/` in the `claude plugin eval` layout.
- Prompts keep the user's language (Spanish cases stay Spanish); add English cases too.
- No real documents in the repository: build inputs in `place-files.sh` (pandoc,
  `evals/_inputs/make_template.py`, python-docx/openpyxl/python-pptx).
- No personal paths; work folders under the home folder (sandboxed apps cannot see `/tmp`).
