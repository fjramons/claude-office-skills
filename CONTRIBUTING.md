# Contributing

These skills are meant to **improve with use**. Each skill tells Claude to notice lessons while
working (a correction, a workaround, a new application quirk, a missed trigger), finish the task,
and then propose the improvement (`plugins/office-skills/references/common.md` §6).

## Flow for every change

1. **Edit the source**, never an installed copy (`~/.claude/plugins/cache/` is replaced on update).
2. If you work with Claude, have it load the `skill-creator` skill before touching a `SKILL.md`.
3. Follow [`docs/CONTRACT.md`](docs/CONTRACT.md).
4. **Add a test that protects the change**: an eval case or grader in
   `plugins/office-skills/evals/`, a trigger phrase, or a check in
   `plugins/office-skills/scripts/selftest`.
5. Bump `version` in `plugins/office-skills/.claude-plugin/plugin.json` and add an entry to
   [`CHANGELOG.md`](CHANGELOG.md).
6. Run, and keep green:
   - `plugins/office-skills/scripts/selftest`
   - `claude plugin validate . --strict`
   - `tests/privacy_scan.sh` (no personal paths, names or document metadata)
   - the evals of the skill you touched (`cd plugins/office-skills && mkdir -p ~/.cache/claude-eval-tmp &&
     TMPDIR=~/.cache/claude-eval-tmp claude plugin eval --case '<skill>-*' --scaffold --allow-tools Bash
     Write Edit`; `--scaffold` generates each case's input files, and `TMPDIR` is explained below)
   - in a manual test with `claude -p` that redirects `XDG_DATA_HOME`, also set
     `FLATPAK_USER_DIR="$HOME/.local/share/flatpak"`. Without it `mcp-launch` cannot find apps
     installed as user Flatpaks (the ArtCraft apps) and their MCP servers fail to connect. Claude Code
     remembers a failed connection for 15 minutes, so your normal sessions can then start
     without those servers too

### What the evals can and cannot check

`claude plugin eval` runs the agent in an OS sandbox (bubblewrap on Linux) whose rules it writes
to `<run dir>/config/settings.json`. Three limits matter here:

- **Bash cannot write, unless `TMPDIR` is outside `/tmp`.** Each run lives in
  `$TMPDIR/claude-eval-XXXXXX/` and may write only to its `home/` and `tmp/`, but the same rules
  deny writes to the whole of `/tmp`. With the default `TMPDIR` the deny wins, and on Claude Code
  2.1.339 Bash gets "read-only file system" even in its own working folder, while the Write tool
  (not confined by bubblewrap) can write. So no script can produce a document and every "the
  .docx exists" grader fails whatever the skill does. Running with `TMPDIR` under the home folder
  (as in the command above) moves the run out of `/tmp` and Bash can write (checked with a
  one-case probe plugin; the only side effect is a harmless `.bashrc: Permission denied`).
- **No network.** The sandbox allows no domain (the manifest's `network.hosts` is not applied), so
  anything that downloads (a new `uv` dependency from PyPI) fails. `uv run --script` of the
  plugin's scripts did work in a run with `TMPDIR` moved; where its packages came from is not
  yet clear.
- **No office apps of the user.** The home folder is unreadable (no ArtCraft or Flatpak user
  installs, no user fonts, no OnlyOffice font index) and there is no session bus, so renders and
  conversions through the apps cannot run. pandoc, system Flatpaks and system fonts are visible.

Read eval results with that in mind:

- **Document conversions and renders** are checked by `selftest`, which runs on your machine
  with the real apps (`render`, `fonts`, `md2docx`... sections). That is the gate for changes to
  the scripts.
- **Evals** check the agent's behaviour: which tool it picks, what it tells the user, that it
  does not overwrite or lose anything, and, with `TMPDIR` moved, the documents that pure-Python
  scripts write. A failing "the PDF exists" grader in a case that needs an office app is the
  sandbox, not a regression; compare with the previous run, and with the `without` arm, before
  blaming the change.
- **The judge sees an abridged trace.** Long runs reach the LLM graders with messages elided
  (`[…20 messages elided…]`). A grader that requires seeing one tool call (e.g. "the JSON was
  written with Write") fails when that call is in the elided part: phrase graders as "fails only
  if the trace shows the wrong thing", and check the result files instead of the calls where you
  can. An LLM judge with `focus: trace` sees only the first 12 and the last 12 messages.
- **Graders cannot run commands or open a PDF or an Office file.** They can read one text file or
  image of the workspace: `focus: { source: file, path: check.txt }` in the grader. When what matters
  is inside a document, have the prompt ask for that evidence in a natural way (a render of the page,
  the extracted text) and grade it, as `pdf-merge-invoices-for-email` and `pdf-redact-before-sending`
  do. For exact things (a figure, a name that must be gone) use `type: regex` on that file: the LLM
  judge failed correct dumps in 3 of 6 runs. The evidence is made by Claude, so `selftest` stays the check of the scripts themselves.
7. Reload: `/reload-plugins` for a local marketplace; for a git marketplace,
   `/plugin marketplace update` and `/plugin update office-skills@claude-office-skills`.
8. Open a pull request.

## Generalise before committing

Lessons come from real use and often contain personal details: names, folders, clients,
corporate templates. **Never commit a real document or template**; build test inputs with
`plugins/office-skills/evals/_inputs/make_template.py`, pandoc or python libraries. Personal
preferences belong in the user's `config.env`.
