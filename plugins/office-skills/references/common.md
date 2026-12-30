# Shared rules for the office-skills skills

Every skill in this plugin (office-convert, word, sheets, slides, pdf) follows these rules. Each
SKILL.md points here; read the section you need when it applies.

Paths below use `${CLAUDE_PLUGIN_ROOT}`, the plugin folder (already expanded in this file when it
is shown to you through a skill; otherwise it is two folders above the skill folder). The shell
does not define it: always write the expanded path in commands.

## 1. Language

- Always answer in the user's language: the language they write in; if you cannot tell, the
  `lang` / `locale` reported by `${CLAUDE_PLUGIN_ROOT}/scripts/env_detect`.
- Scripts print short English messages, JSON and `RESULT_OK` lines. **Never paste them to the user
  as they are**: relay what matters, translated (what was found, what was lost, what needs a decision).
- Content you create for the user is in the user's language unless they ask otherwise or the
  source dictates it: slide text, headings, cover fields, speaker notes, credits, file names you
  choose. A script written in English gives an English deck; a translation uses the target language.

## 2. Configuration

User settings live in `~/.config/claude-office-skills/config.env`, managed only through
`${CLAUDE_PLUGIN_ROOT}/scripts/office-config` (`path`, `show`, `get`, `set`, `unset`). The file
is parsed, never executed. Personal data (templates, folders, author name) goes there, never into
the plugin.

| Key | Meaning | Default |
|---|---|---|
| `OFFICE_WORK_DIR` | Scratch folder the sandboxed apps can see (renders, tests) | `~/.local/share/claude-office-skills/work` |
| `OFFICE_KEEP_DIR` | Where to keep results when the session has no project folder | *(ask the user)* |
| `OFFICE_MCP_READ_ROOTS` / `OFFICE_MCP_WRITE_ROOTS` | Extra folders (`:`-separated) the ArtCraft MCP servers may read / write, on top of the project folder | *(empty)* |
| `OFFICE_AUTHOR` | Plain author name, used only when no identity matches (below) | *(empty = "Claude" for changes)* |
| `OFFICE_TEMPLATE_DOCX`, `OFFICE_TEMPLATE_PPTX` | The user's corporate templates | *(empty)* |
| `OFFICE_DOCBUILDER_CHANNEL`, `OFFICE_DOCBUILDER_DIR`, `OFFICE_BIN_DIR`, `OFFICE_UPDATE_CHECK_DAYS` | ONLYOFFICE Document Builder install (see office-convert) | `free`, `~/.local/opt/onlyoffice-documentbuilder`, `~/.local/bin`, `30` |
| `ACCEPTED_LIMITATIONS_<SKILL>` | Comma list the user approved, e.g. `no-onlyoffice,no-live` | *(empty)* |
| `SETUP_DONE_<SKILL>` | Date the first-run setup finished | *(empty = first run)* |

`<SKILL>` is the skill name in capitals with `-` → `_` (`OFFICE_CONVERT`, `WORD`, …).

**Identities for authorship** live next to it, in `identities.json`: one per organisation, keyed by
e-mail domain (name as the organisation's directory shows it, e-mail, directory object id, tenant).
Office keeps only the name in Author / Last modified by and looks it up in the directory; the
e-mail and id go in `word/people.xml` / `ppt/authors.xml` for comments and tracked changes. Add one
with `office-config identity learn FILE` from a document the user saved with that account
(`--email-from-git DIR` takes the e-mail from a repository of that organisation); `identity
resolve [--domain D] [--for PATH] [--doc FILE]` says which one a document gets: the domain of
the repository's local git e-mail, else the document's organisation (sensitivity label, people
in it), else the default entry, else `OFFICE_AUTHOR`. No folder names are stored.

Folder conventions:

- **Project folder:** results go next to their source, or in the project folder.
- **No project folder:** tests in `OFFICE_WORK_DIR/YYYYMMDD <name>`; results to keep in
  `OFFICE_KEEP_DIR/YYYYMMDD <name>`. If `OFFICE_KEEP_DIR` is empty, ask once and offer to save the
  answer with `office-config set OFFICE_KEEP_DIR …`.
- **Never `/tmp` for anything an office app must open**: Flatpak apps have a private `/tmp`.

## 3. First-run setup

Run it when `office-config setup-status <skill>` prints `pending`, or when the skill's `check`
fails.

**Quick path:** if `check` says `STATUS ok`, tell the user in one line what was found, record it
with `office-config setup-done <skill>` and carry on. No question needed.

Otherwise:

1. Run `env_detect` (or the skill's `check`). Tell the user what is there and what is missing.
2. Propose only steps that make sense on their platform and **ask before installing or changing
   anything** (Flathub `flatpak install --user`, Homebrew casks, `uv`, `pandoc`, ONLYOFFICE
   Document Builder through `docbuilder.sh install`).
3. Steps that need administrator rights (`sudo apt …`, system packages): never run them. Give the
   exact commands, one per line, what each does and how to check afterwards.
4. **Sandbox folders** (Flatpak ArtCraft apps): if `env_detect` shows that the app cannot see the
   folders the user works in, give the command for each folder, or point to Flatseal
   (app → Filesystem → Other files):
   `flatpak override --user --filesystem=<folder> ai.storyteller.<app>`.
   A symlink that leaves the home folder (e.g. a synced drive linked into `~`) needs its target
   granted too.
5. If something stays missing, explain what is limited and ask permission to continue; record
   `office-config setup-done <skill> "<accepted limitations>"`. `office-config reset <skill>`
   forgets it.

**Non-packaged tools** (ONLYOFFICE Document Builder): the first time a session needs one, run its
`check`. If it reports `update_available`, tell the user (installed vs. latest, download size from
`plan`) and offer to update; download only after an explicit yes. Never watch websites for updates.

## 4. Documents that are open elsewhere

Before writing a file (or a new file with the same name), run
`${CLAUDE_PLUGIN_ROOT}/scripts/open_guard FILE`:

- exit 0: not open, go ahead;
- exit 3: open (lock file or a process holds it). **Never save over it.** Tell the user which app
  has it and offer: (a) they close it and you continue, (b) you write `<name>.claude.<ext>` next to
  it and they reload or compare, or (c) when `live` lists a GridCraft/DeckCraft/PdfCraft with a
  control port, edit live through that app (only if the user asks for live work).

Never overwrite the user's original without saying so; by default write a new file
(`<name> (edited).<ext>` or what the user asked for).

## 5. Routing: which tool for which job

The fixed roles (details in each skill and in the repository's `docs/compat-matrix.md`):

| Job | First choice | Fallback / check |
|---|---|---|
| New document, deck, sheet, PDF from scratch | ArtCraft app via MCP (WordCraft, DeckCraft, GridCraft, PdfCraft) | Built-in `docx`/`pptx`/`xlsx`/`pdf` skills (code generation) |
| Edit a file received from Microsoft 365 | Minimal OOXML edit: `word` (`docx_ops.py`) for .docx, `slides` (`pptx_ops.py`) for .pptx, `sheets` (`xlsx_ops.py`) for .xlsx/.xlsm | ONLYOFFICE Document Builder; **never a full ArtCraft re-save** (it drops fields, SVG, transitions, defined names) |
| Review with tracked changes / comments, translate keeping the format | `word` (`docx_ops.py edit --track`, `export`/`import`) | `fidelity_check` |
| Compare two versions of a .docx | `word`: `docx_ops.py diff` (redline as tracked changes, self-verified) | WordCraft `review.compare` (marks whole tables) |
| Render, preview, export to PDF | `scripts/oo_render` (OnlyOffice x2t > LibreOffice > ArtCraft CLI) | — |
| Did an edit lose anything? | `scripts/fidelity_check ORIGINAL RESULT` | Fix and re-check before handing over |
| Markdown → Word with a corporate template | `office-convert` (`md2docx.py`) | Plain pandoc for simple cases |
| New presentation from an outline, notes or documents (corporate template) | `slides`: `md2deck.py` (DeckCraft over MCP, then `pptx_fix`) | DeckCraft MCP tools for touches; built-in `pptx` skill |
| Read or change text in a received .pptx | `slides`: `pptx_ops.py dump` / `edit` (minimal XML edit) | Document Builder / built-in `pptx` skill for new slides; never a DeckCraft re-save |
| New workbook (data, formulas, tables, charts) | `sheets`: `xlsx_build.py` spec (GridCraft over MCP; results calculated and checked) | GridCraft MCP tools for touches; built-in `xlsx` skill |
| Read, change or recalculate a received .xlsx/.xlsm | `sheets`: `xlsx_ops.py dump` / `set` / `recalc` (minimal XML edit; GridCraft recalculates on a copy) | Structural changes: GridCraft on a copy + `fidelity_check`; never a GridCraft re-save of the original |
| Tables in a PDF, Word document, web page or CSV → Excel | `sheets`: `tables_extract.py` (locale-aware numbers) → `xlsx_build.py` | Scanned PDFs: `pdf` first (`pdf_ops.py ocr`; `extract --tables` for photos and poor scans) |
| PDF pages: merge, pick, reorder, rotate, split | `pdf`: `pdf_ops.py merge` / `pages` / `split` (PdfCraft on a staged copy) | Built-in `pdf` skill (pypdf) |
| Fill a PDF form (with or without fields), visual signature | `pdf`: `pdf_ops.py fill` / `place` | Certificate signatures: the user, in PdfCraft or their own tool |
| Redact personal data; check a redaction; OCR; compress; PDF/A | `pdf`: `pdf_ops.py redact` (verified) / `audit` / `ocr` (ocrmypdf > PdfCraft) / `compress` / `pdfa` | Never black boxes drawn on top |
| Password-protect or unlock a PDF | `pdf`: `pdf_ops.py protect` / `unlock`, run by the user in their own terminal | Never a password through Claude |
| Vector graphics / animation for slides | DeckCraft native shapes and animations | OnlyOffice (Document Builder) → `media-skills` (`inkscape`, `blender`, `kdenlive`) if installed |

Skills from other plugins are used by name; if one is not installed, skip it and say so.

## 6. Improving the skills as you use them

A **lesson** is: a correction from the user; an error and its workaround; a new trap of an app or
version; a step you had to improvise that a script could do; a request that should have triggered
a skill and did not, or the other way round.

1. **Finish the user's task first.** Never change a skill silently.
2. At the end, tell the user in one line and propose the improvement.
3. If they say "not now", append it to the lessons inbox (`office-config learnings-path`;
   Markdown, one entry per lesson: date, skill, what happened, proposed change). Mention pending
   entries for a skill once, the next time it is used.
4. Accepted changes go to the plugin's source (`CONTRIBUTING.md` in the repository) with a test
   that protects them, generalised first: no personal paths, names or one-off details.
5. Personal preferences are configuration (`office-config set …`), not skill changes.
