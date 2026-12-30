# claude-office-skills

Skills and MCP servers for [Claude Code](https://code.claude.com) that let Claude work with the
office suites installed on your own computer — the ArtCraft suite (WordCraft, GridCraft,
DeckCraft, PdfCraft) and ONLYOFFICE — while keeping files received from Microsoft 365 intact.

| Skill | What it does |
|---|---|
| **office-convert** | Markdown → Word on your **corporate template in one pass** (cover, table of contents with real page numbers, headers, footers, back cover); simple pandoc conversions; render and export to PDF; check that an edit lost nothing. |
| **word** | Create, edit, review and comment Word documents; translate keeping the format. |
| **sheets** | Data, formulas, charts and pivot tables; extract tables from PDF or Word into a spreadsheet. |
| **slides** | Presentations from a script, notes or a template, with freely licensed images, native vector shapes and animations. |
| **pdf** | Merge, reorder and split; fill forms (also printed ones without fields) with a visual signature; redact personal data and prove it is gone; OCR scans (Spanish too); read photos and poor scans into Markdown with a local model (optional); compress, PDF/A, page numbers; passwords typed only by you. |

The skills talk to you in **your language** (they are written in English; Claude answers and
relays every script message in the language you use, or your system locale).

## How the work is split

| Job | Tool |
|---|---|
| New documents, decks, sheets and PDFs; live work in an open window | ArtCraft apps through their MCP servers (bundled in the plugin) |
| Editing a file that came from Microsoft 365 | Minimal OOXML edits (Anthropic's built-in `docx`/`xlsx`/`pptx` skills or Python libraries) or ONLYOFFICE Document Builder — never a full re-save through an alpha app |
| Rendering, previews, PDF export | ONLYOFFICE's converter, then LibreOffice, then the ArtCraft CLIs |
| Checking an edit | `fidelity_check`: parts, features (fields, comments, tracked changes, charts, SmartArt, macros…) and rendered text of original vs. result |
| A document that is open in another app | detected (`open_guard`); Claude never saves over it |

Measurements behind these choices: [`docs/compat-matrix.md`](docs/compat-matrix.md).

## Requirements

| | Needed for |
|---|---|
| WordCraft, GridCraft, DeckCraft, PdfCraft (Flatpak or native) | MCP servers, new documents, live work |
| ONLYOFFICE Desktop Editors | rendering closest to Word; reviewing results |
| pandoc, [`uv`](https://docs.astral.sh/uv/) | Markdown → Word, Python helpers |
| LibreOffice (optional) | fallback renderer; the built-in skills' recalculation |
| poppler-utils; ocrmypdf + tesseract language data, Ghostscript (optional) | pdf skill: reading and checks; OCR beyond English; PDF/A of files without embedded fonts |
| llama.cpp and a vision model such as GLM-OCR (optional) | pdf skill: `extract`, photos and poor scans to Markdown without leaving your computer |
| ONLYOFFICE Document Builder (optional) | scripted edits with OnlyOffice's engine; installed on request by `docbuilder.sh` |

Linux is supported and tested. macOS is expected to work for the native apps but is untested.

## Install

```text
/plugin marketplace add fjramons/claude-office-skills
/plugin install office-skills@claude-office-skills
```

or from a local clone: `/plugin marketplace add /path/to/claude-office-skills`.

The first time you use a skill, Claude checks your system (`scripts/env_detect`), tells you what
is installed and what is missing, and proposes the steps for your platform. **Nothing is installed
without your approval**; commands that need administrator rights are shown to you to run.

On Linux, give the Flatpak apps access to the folders where your documents live — see
[`docs/sandbox.md`](docs/sandbox.md) (one command, or Flatseal).

## Configuration

Settings live in `~/.config/claude-office-skills/config.env` (parsed, never executed); see
[`config.env.example`](config.env.example). Claude manages it with
`plugins/office-skills/scripts/office-config`. Your templates, folders and author name go there,
never into the plugin.

## Permissions

A hook lets a few **read-only** commands run without a prompt (environment detection, config
queries, `open_guard`, version checks). Everything that writes, renders, installs or downloads
keeps the normal prompt. See [`docs/permissions.md`](docs/permissions.md).

## Development

See [`CONTRIBUTING.md`](CONTRIBUTING.md) and [`docs/CONTRACT.md`](docs/CONTRACT.md). Tests:

```bash
plugins/office-skills/scripts/selftest
claude plugin validate . --strict
tests/privacy_scan.sh
```

## Licence

MIT. ONLYOFFICE, ArtCraft, LibreOffice and pandoc are separate products under their own licences;
this plugin only calls them.
