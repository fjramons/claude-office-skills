---
name: office-convert
description: Convert, render and check office documents with the local suites (ONLYOFFICE, ArtCraft, LibreOffice, pandoc). Use it whenever the user wants Markdown turned into a Word document on their corporate or company template (cover page, table of contents with page numbers, headers, footers, numbering) in one go, a quick Markdown → .docx, a PDF or preview of a .docx/.xlsx/.pptx, a format change (docx↔odt, xlsx→csv, pptx→pdf…), to know whether an edited or converted file lost anything compared with the original, or to open a result in ONLYOFFICE for review — even without naming a tool, e.g. "turn this README into a Word doc with our template", "export the deck to PDF", "did the conversion break anything?", "pásame este markdown a Word con la plantilla corporativa", "hazme el PDF de este Excel", "¿se ha perdido algo al convertirlo?". Also use it whenever another office task needs a render, a PDF export, a fidelity check or ONLYOFFICE Document Builder.
---

# office-convert

Markdown → Word on a real template, renders and exports, and fidelity checks, using the apps
installed on this computer. Shared rules (language, configuration, first run, open documents,
routing, lessons): `${CLAUDE_PLUGIN_ROOT}/references/common.md` — read §1 and §4 before the first
write in a session, §3 on first use.

Scripts (always quote the paths, they may contain spaces):

| Script | Use |
|---|---|
| `"${CLAUDE_SKILL_DIR}/scripts/check"` | status: pandoc, uv, render engines, Document Builder, template |
| `"${CLAUDE_SKILL_DIR}/scripts/md2docx.py"` | Markdown → .docx on a full template (run with `uv run --script`) |
| `"${CLAUDE_PLUGIN_ROOT}/scripts/oo_render" IN OUT [--engine …]` | render / convert to a new file |
| `"${CLAUDE_PLUGIN_ROOT}/scripts/fidelity_check" ORIGINAL RESULT` | what was lost or gained |
| `"${CLAUDE_PLUGIN_ROOT}/scripts/open_guard" FILE` | is the target open in another app? |
| `"${CLAUDE_SKILL_DIR}/scripts/docbuilder.sh" check\|plan\|install\|update\|path` | ONLYOFFICE Document Builder |
| `"${CLAUDE_PLUGIN_ROOT}/scripts/office-config" …` | settings and first-run state (not on the PATH: always use this full path) |

Start with `check` (auto-approved, read-only). If `office-config setup-status office-convert`
says `pending`, follow common.md §3 (quick path when `STATUS ok`).

## 1. Markdown → Word

Pick the path by what the template has to keep:

**Simple** — no cover, no table of contents, or no template at all: plain pandoc is enough and
easiest to reason about.

```bash
pandoc "in.md" -f markdown+table_captions+simple_tables --resource-path="<folder of in.md>" \
  --reference-doc="<template.docx>" -o "out.docx"
```

(`--reference-doc` takes styles only — pandoc discards the template's cover, TOC, headers and
back cover. Omit it when there is no template. `.dotx` must be converted first: use md2docx or
ask for a .docx.)

**Corporate template** — the template has a cover, a TOC, headers/footers, page numbers, a back
cover, and the user wants them kept: use md2docx. It composes the pandoc body into the full
template, fills the cover, rebuilds the TOC with real page numbers (from a render) and formats
DATE fields in the document's language.

```bash
uv run --script "${CLAUDE_SKILL_DIR}/scripts/md2docx.py" "in.md" "template.dotx" -o "out.docx" \
  [--set "Placeholder text=Value"] [--lang es-ES] [--author NAME] [--h1-title] [--drop-paragraph TEXT] \
  [--resource-path DIR] [--date YYYY-MM-DD] [--update-on-open]
```

- Template: the one the user gives; else `office-config get OFFICE_TEMPLATE_DOCX`; else ask (and
  offer to remember it with `office-config set OFFICE_TEMPLATE_DOCX …`).
- **Cover fields**: md2docx replaces literal text of the template. Look at the cover first
  (`pandoc template.docx -t plain | head -40`, or unzip `word/document.xml`) to find the
  placeholder texts ("DOCUMENT TITLE", "Client name", "Version 0.0"…), then map them in the
  Markdown front matter or with `--set`:

  ```yaml
  ---
  title: Migration plan            # document properties
  author: Jane Doe
  date: 2026-03-01                 # DATE fields
  lang: es-ES                      # document language (same as --lang)
  template-fields:                 # cover placeholder text → value
    DOCUMENT TITLE: Migration plan
    Client name: ACME
  ---
  ```

  Ask the user for values you cannot infer; do not invent a client or a version number.
  Changing the user's Markdown to add front matter is an edit: prefer `--set` and `--lang`.
  A cover placeholder with no value (a subtitle nobody gave) can be blanked with `--set "Document subtitle="`.
- **Author**: `--author`, else front matter `author`, else the user's identity for the
  document's organisation (`office-config identity`, the directory name Office uses to show the
  person's card and e-mail; `author_source` says which) fills Author and Last modified by. Without
  any, both are left blank: the template's author never travels into the new document
  (`template_author_cleared`). Do not fall back to `git config user.name`: Office does not find
  that spelling in the organisation's directory. Do not put the author's name in the visible text
  unless the user wants it there.
- **GitHub-style Markdown** (a README): headings get GitHub's ids, so `[see](#3-scope)` links
  keep working; a "Contents" section that only lists internal links is dropped when the template
  has a TOC (`manual_toc_dropped`; `--keep-manual-toc` keeps it); an SVG figure with a PNG of the
  same name beside it uses the PNG (`svg_as_png`). When the first `#` heading is the document's
  title, pass `--h1-title`: it leaves the body, becomes the title property and `{title}` in
  `--set` values (`--set "DOCUMENT TITLE={title}"`), and `##` sections become Heading 1.
- **Language**: pass `--lang` with the document's language (the language the Markdown is written
  in, e.g. `es-ES`) when it differs from the template's. It sets the proofing language and the
  language of DATE fields (Spanish month names instead of English). The date's layout is the
  template's own picture: `d MMMM yyyy` gives "6 diciembre 2026", not "6 de diciembre de 2026";
  mention it and change it only if asked. Fixed text of
  the template itself ("Contents", "Page X of Y") is the company's: leave it unless asked.
- The body replaces the template's sample body (from the first Heading 1 after the TOC up to the
  back cover). A template may mark the spot with a paragraph `{{BODY}}`.
- md2docx also adds to its copy of the template the styles pandoc needs and the template lacks
  (`styles_added`, without formatting, so they look like the template's Normal) and repairs a
  `w:zoom` that fails schema validation (`fixed_zoom`). The template file itself is never changed.
- Templates as they come from companies, handled on the way: a TOC typed as a bare field
  instead of a TOC block (`toc_field_wrapped`), Heading 1 listed only through the TOC's `\t`
  switch, a TOC field closed in an empty paragraph of its own; a Normal style with an exact line
  height, which would crop pictures to a thin strip (`pictures_unclipped`); bullets moved to the
  template's own "List Bullet" styles (`bullets_to_template_style`; bullets nested under numbered
  items keep pandoc's list, `--keep-pandoc-lists` keeps all of them); duplicated list overrides
  that break the schema (`duplicate_list_overrides_removed`); TIME fields refreshed with DATE ones.
- **Guidance for authors** in the template ("Update this table…", "Use style X for…") stays
  unless you drop it: `template_text_before_body` (and a WARNING) lists what remains between the
  TOC and the body. If it is guidance, run again with `--drop-paragraph "<start of each text>"`;
  if it is real content (a history table, a disclaimer), keep it.
- Read the `RESULT_OK` JSON: `toc` (`rebuilt` or `update-on-open`), `toc_pages_found` (n/n means
  every TOC page number was located; md2docx renders again until the numbers stop moving, `toc_passes`), `placeholders` (how many times each was replaced) and any
  `[md2docx] WARNING` (placeholders not found…). `toc: update-on-open` means the template's TOC
  is not standard or its page numbers could not be located: md2docx then asks Word to refresh
  fields on open; tell the user (LibreOffice/ONLYOFFICE may show the old numbers until updated).
- Then render it (§2) and look at the cover, the TOC page and one body page before saying it is
  done — a PDF page as an image is the quickest check.

## 2. Render, export, convert

`oo_render IN OUT` writes a new file; the extension of OUT picks the format (pdf, docx, xlsx,
pptx, odt, ods, odp, txt, csv, html). Engine order with `auto`: OnlyOffice x2t (closest to
Microsoft Office layout) > LibreOffice > the matching ArtCraft CLI. It never overwrites IN.

- The output folder must be one the sandboxed apps can see (the project folder or
  `OFFICE_WORK_DIR`), never `/tmp`.
- **Garbled text.** x2t sees only the fonts in OnlyOffice's font index, which the editors rebuild
  when they start: a font installed since OnlyOffice last opened is drawn with a substitute (text
  glued or garbled). If `fidelity_check` or the warning points at a font that is installed, open
  and close OnlyOffice once and render again. For .docx/.pptx → PDF, `oo_render` compares
  the PDF text with the document text; when it is garbled it tries the next engine and says so
  in `warning`. Mention it if the user wanted OnlyOffice's layout specifically. With `--engine`
  there is no fallback; check `text_kept` yourself.
- **Accents in the PDF text.** Some fonts (Cambria) split accented letters in two, so the page
  looks right but the PDF's text has "senalizacion": search, copy and screen readers fail. With
  the default engine `oo_render` fixes it by itself (`fixed`: LibreOffice renders a temporary
  copy with the font's `ccmp` feature off: same font, same layout, the source is not touched).
  `accents_lost: true` means it could not (LibreOffice missing, `--engine onlyoffice`, or
  `fix_failed` with the reason; a busy LibreOffice can fail: run `oo_render` again): tell
  the user when the PDF will be searched or copied from, and offer the default engine. Do not
  swap the font without asking; it changes the look.
- x2t does not refresh fields; md2docx already did. For a document whose fields are stale,
  say so rather than presenting the cached numbers as current.
- To look at pages: `pdftoppm -r 60 -png -f N -l N out.pdf page` and read the PNG.
- For a native export inside an ArtCraft app (e.g. a deck being built through DeckCraft's MCP),
  the app's own export is fine; use `oo_render` to double-check layout against Word.

## 3. Did anything get lost?

After any conversion or edit of a document that came from someone else (Microsoft 365, a client,
a template), run:

```bash
"${CLAUDE_PLUGIN_ROOT}/scripts/fidelity_check" "original.docx" "result.docx"
```

Both files must be office documents (.docx/.xlsx/.pptx). For a PDF export there is nothing to
run here: `oo_render` already compared the PDF text with the document (`text_kept`, `warning`).

`RESULT_OK` → nothing structural lost and the document's text kept. `RESULT_LOSS` lists
`lost` / `gained` features as `[before, after]` (fields, comments, tracked changes, charts,
SmartArt, macros, SVG, transitions, defined names, headers…) and `text` (share of the
document's own text kept, below 0.98). Read the extra keys before concluding:

- `text_kept` compares the documents' XML text, ignoring the cached results of fields (an app
  that refreshes a date or page numbers did not lose text).
- `render.warning`: the rendered text differs although the document text is intact — refreshed
  fields, layout or fonts, not lost content. Do not report it as lost text.
- `fonts_missing`: fonts the documents use that are not installed here and have no close
  substitute; renders here will not look like the author's.
- Gained headers/footers or fields after a LibreOffice save are usually the same content split
  differently (first-page / even-page variants), not new content.
- `rendered_pages`: the page count changed (lost page breaks, different pagination).
- Damage that keeps every word but shows later (.docx), all of it real loss to report:
  - `fields_changed`: a field code was rewritten (`[before, after]`); e.g. a date picture
    `d\ MMMM\ yyyy` shows the backslashes when the field refreshes.
  - `toc_titles_inside_page_fields`: TOC entries whose title was moved inside the page-number
    field; the first field update (F9, printing) replaces every title with a number or
    "Error! Bookmark not defined".
  - `compat_mode`: Word's compatibility mode went down (e.g. 14 → 12, Word 2010 → 2007); Word
    shows "[Compatibility Mode]" and layout can shift.
  When nobody changed the text on purpose (open-and-save in another app), the simplest fix is to
  send the original; otherwise redo the edit on the original (common.md §5).

Explain to the user what each
loss means in practice and fix it before handing over (usually by doing the edit another way:
see common.md §5), or get an explicit OK to accept it. Gains such as bookmarks added by md2docx
are expected. `--no-render` skips the render when no engine is available.

## 4. Review in ONLYOFFICE

When the user wants to look at the result, offer to open it: the `gui` command from
`env_detect onlyoffice` plus the file. Remind them that while it is open, Claude will not write
over it (`open_guard`).

## 5. ONLYOFFICE Document Builder

Needed for scripted edits with OnlyOffice's own engine (the fallback when an ArtCraft app cannot
do something or saves it badly). The first time a session needs it:

1. `docbuilder.sh check` (auto-approved; queries the network at most every
   `OFFICE_UPDATE_CHECK_DAYS` days).
2. `STATUS missing` → explain what it is for, show `docbuilder.sh plan` (size, source) and ask;
   `install` only after a yes.
3. `update_available: true` → tell the user installed vs. latest and the download size, offer
   `update`; download only after a yes. Never browse websites to look for versions.
4. Run scripts with the `docbuilder` executable from `docbuilder.sh path`. Its working files go
   in the project folder or `OFFICE_WORK_DIR`.

The default `free` channel installs 8.2.0, the last release without a watermark; newer releases
stamp "Unregistered Version" on every saved document unless a commercial licence is installed.
Never try to remove that watermark by other means.

## Working with the built-in docx / xlsx / pptx / pdf skills

Those skills generate and edit documents by code and include an OOXML schema validator;
`check` prints its path as `docx_validator` (empty when the skill is not installed). Run it as
`uv run --with defusedxml --with lxml python3 "<docx_validator>" FILE.docx` from its folder's parent. Use them together with this one: after md2docx or any OOXML edit,
their validator is a good final gate. They call `soffice`; with a Flatpak LibreOffice, offer to
copy `${CLAUDE_PLUGIN_ROOT}/scripts/soffice` to `~/.local/bin/soffice` (a copy, not a link).
