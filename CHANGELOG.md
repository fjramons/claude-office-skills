# Changelog

All notable changes to `office-skills`. Versions follow [semver](https://semver.org).

## [0.1.9] - 2026-12-31

- `word`: `docx_ops.py edit` inserts new paragraphs with `{"after": …, "paragraphs": […]}`, tracked
  with `--track`. Each takes a style of the document or, with `like`, the style, numbering and letter
  format of an existing paragraph, without the tracked changes that one carries. It works on
  documents that already have other people's changes, which stay untouched.
  Why: `edit` only replaced text inside a paragraph and `diff` refuses such documents, so proposing a
  new subsection needed a script of its own.
  Rejecting the insertion gives back the document as it was, also after the last paragraph of a table
  cell or of the document, before a table, and with a comment (checked with LibreOffice's accept all
  and reject all).
- Tests: selftest `word.insert-*`; eval `word-insert-section-tracked`; a trigger phrase.

## [0.1.8] - 2026-12-30

- `pdf`: new optional command `pdf_ops.py extract FILE -o OUT.md`, which reads photos and poor scans
  into Markdown with a vision model run by llama.cpp on the same computer (loopback only, one-time
  key, offline mode, no proxy). The model is configuration (`PDF_OCR_MODEL`, `PDF_OCR_MMPROJ`, and
  an optional slower `PDF_OCR_CAREFUL_*` for `--careful`); nothing is downloaded. `--tables` adds a
  reading by cells and reports the figures on which both readings disagree; cut or looping
  answers are reported in `pages_incomplete`. `ocr` still uses tesseract: it is what makes a
  searchable PDF.
  Why: on 8 synthetic Spanish documents (invoice, borderless table, two columns, photographed
  receipt, formulas, low resolution, photographed table, dense figures) tesseract got 81.4 % of the
  table cells exactly right (37 of 93 in photos) and GLM-OCR 99.7 % (93 of 93), with 27 and 1 figures
  that were not in the original. On clean scans of tables both do well (132 and 133 of 133). Gemma 4 12B
  matched GLM-OCR on the 4 documents it was tried on, about 8 times slower.
- `pdf`: `merge` with a single image or `.txt` converts it to PDF instead of refusing.
- `pdf` `check`: reports the models `extract` can use, and says so when a configured one is missing.
- Tests: selftest `pdf.extract-*` (with a stand-in for llama-server) and `pdf.merge-single-image`;
  eval `pdf-extract-photo-table`; a trigger phrase.
- Evals `pdf-merge-invoices-for-email` and `pdf-redact-before-sending`: legibility and metadata are
  graded on a render and a text dump that the prompt asks for, not on the trace, of which the judge
  sees only the first and last 12 messages (it failed results whose checks were in between).
  Size, metadata and remaining content are now checked with regular expressions.
  CONTRIBUTING explains the pattern.

## [0.1.7] - 2026-12-16

Lessons from validating 0.1.6 and running its evals.

- `word` SKILL.md: write the edits JSON (and the translated segments) with the Write tool, in a
  file of its own, not with a heredoc or `>` in the command that runs `docx_ops.py`: quotes and
  accents break inside long shell lines, and permission rules or hooks may refuse a command that
  writes a file and names the plugin's scripts (seen in the 0.1.6 first-run check). The example
  `edit` command no longer passes `--author "<author>"`: authorship is automatic since 0.1.6.
- CONTRIBUTING: why evals fail in the `claude plugin eval` sandbox. Each run lives under
  `$TMPDIR` and may write only to its own `home/` and `tmp/`, but the rules also deny writes to the
  whole of `/tmp`, so with the default `TMPDIR` Bash cannot write anywhere (the Write tool can).
  Running the evals with `TMPDIR` under the home folder fixes it (checked with a one-case probe);
  no network and no user apps remain. The eval command now sets `TMPDIR`.
- CONTRIBUTING: the LLM graders see an abridged trace (messages elided), so a grader must not
  require seeing a given tool call.
- Tests: grader `08-the-edits-json-is-written-with-write` in `word-review-contract-tracked`
  (fails only if the trace shows the JSON written from Bash).

## [0.1.6] - 2026-12-15

Authorship as Office shows it. Office keeps only a display name in Author / Last modified by and
looks that exact name up in the organisation's directory to show the person's card and e-mail; the
e-mail and directory id live in `word/people.xml` / `ppt/authors.xml` for comments and tracked
changes. Documents written with a git or personal spelling of the name showed an incomplete
author, and edits left the previous person as Last modified by.

- `office-config identity learn|resolve|show`: one identity per organisation, keyed by e-mail
  domain, in `identities.json` next to `config.env` (no folder names stored). `learn` takes the
  name from a document the user saved with that account and the e-mail and directory id from its
  people (or `--email`, `--email-from-git DIR`); `resolve` picks the identity by the repository's
  local git e-mail, the document's organisation (sensitivity label tenant, people in it), the
  default entry, then `OFFICE_AUTHOR`.
- `word` (`docx_ops.py edit|import|diff`): the saved file gets Last modified by = the editor's
  identity, a new modified date and revision + 1; Author and creation date are kept. Tracked
  changes and comments are signed with that identity (initials without the unit suffix), and
  `word/people.xml` gets the person with their directory id when it is known (never invented). A
  no-op import still gives back the same package. `--editor`, `--no-touch-props`; the result
  reports `last_modified_by` and `editor_source`.
- `md2docx` and `md2deck`: without `--author` or front matter `author`, Author and Last modified by
  are the resolved identity (`author_source`); still never the template's people.
- SKILL.md of `word`, `office-convert` and `slides`, and `common.md` §2: authorship and identities.
- Tests: `selftest config` (learn, resolve by domain and by the document's people, mode 600, no
  paths stored) and `selftest word` (`word.edit-sets-last-editor`, `word.no-touch-props`); eval case
  `word-edit-sets-last-editor`.

## [0.1.5] - 2026-12-11

- `md2deck`: a diagram item whose caption holds another colon (`- "18 → 11": servers: after the
  merge`) made the whole block invalid YAML, and the diagram was dropped with only a warning while
  the build still said `RESULT_OK`. Such items are now quoted (the first `: `, or the quoted key,
  splits figure and caption; the rest stays in the caption), the diagram is drawn, and a warning
  asks to quote them in the outline. Found by a first-run test of 0.1.4.
- `slides` SKILL.md: captions with a colon go in quotes.
- Tests: `selftest slides` adds `md2deck-diagram-caption-with-colon` (the stats block it builds now
  has such a caption: the diagram is drawn with the full caption and the warning is given).

## [0.1.4] - 2026-12-11

- `slides`: the Markdown outline kept next to the deck (`<name>.md`) never overwrites a file that
  is already there, typically the source itself (`notes.md` → `notes.pptx`); it is written as
  `<name> (outline).md` and the answer says so. Found validating 0.1.3: a first run had to avoid
  overwriting `update.md` on its own.
- Tests: eval case `slides-md-source-keeps-its-name` (the source stays byte-for-byte, the outline
  is kept under another name, the deck covers the notes).

## [0.1.3] - 2026-12-11

`md2deck` with corporate PowerPoint templates made in-house (custom layout names, no layout types).

- Layouts are chosen by role (cover, section divider, content, two content, title only) from the
  template's own XML when its layouts have no OOXML type; before, md2deck stopped with
  `no layout "titleAndContent"`. Templates whose layouts carry types keep DeckCraft's generic
  names (unchanged). The result's `layouts` lists the choice; a role the template lacks falls back
  to the title-only layout, with the text in a box over the content area (now with bullets and a
  size that fits, instead of unbulleted 12 pt text).
- A fixed text the template shows in a small placeholder of (almost) every layout, such as a
  classification label ("General", "Internal"), is filled on every slide (`labels_filled`); before,
  it was deleted with the other empty placeholders. Content goes only into the big placeholders
  (not into column headings or footnote boxes).
- A cover with separate boxes gets subtitle, author and date one per box, in reading order; before,
  all three were stacked in the first body placeholder.
- Fonts: a font DeckCraft reports missing is checked with fontconfig by family, full and
  PostScript name (a theme font such as `Sans-Regular` was reported missing although installed),
  and fonts the theme, master or layouts name that are not installed are listed with where they
  are used.
- A template whose zip has an entry with a wrong CRC is repaired in the working copy (warning);
  before, a `.potx` with one failed to convert.
- `--author`: Author and Last modified by are `--author` or the front matter's author, else blank;
  never the template's people, which DeckCraft kept (Last modified by, revision, dates). New dates,
  revision 1 (`template_author_cleared`).
- A content title longer than its title box holds (one line high, no shrinking, size and caps from
  the template) is warned about: it runs into the content.
- `slides` SKILL.md documents all of it.
- Tests: `selftest slides` builds a synthetic corporate template with those traits and checks
  `md2deck-template-layouts-by-role`, `md2deck-template-warnings-crc-fonts-title` and
  `md2deck-template-label-cover-people`.
- `slides` SKILL.md: the schema validator (the docx skill's, which also takes a .pptx) reports on
  slides only the defects PowerPoint refuses or repairs, not every schema error, so "All
  validations PASSED!" does not mean schema-perfect XML. `selftest slides` checks that scope
  (`validator-scope-as-documented`: an empty text body fails, an unknown element passes), so the
  note is flagged if the validator changes.

## [0.1.2] - 2026-12-10

`md2docx` with corporate templates as companies ship them, and GitHub-style Markdown.

- TOC typed as a bare field in the body (no "Table of Contents" content control) is wrapped and
  rebuilt (`toc_field_wrapped`); before, md2docx reported `toc: none` and left the template's
  sample entries. Heading levels come from `\o` and from the `Heading N` styles listed in `\t`
  (a template with `\o "2-3" \t "Heading 1,1"` lost every Heading 1). A TOC field closed in an
  empty paragraph of its own keeps its closing mark (before, it was dropped with the old entries).
  The field code is left as the template had it.
- Pictures in paragraphs that inherit an exact line height (a template's Normal) were cropped to
  one line: they get automatic line spacing (`pictures_unclipped`); Figure and Captioned Figure
  keep "keep with next" so a picture stays with its caption.
- Bullets go to the template's "List Bullet", "List Bullet 2", "List Bullet 3" styles when they
  carry a numbering (`bullets_to_template_style`); bullets nested under numbered items keep
  pandoc's list. `--keep-pandoc-lists` turns it off.
- docxcompose's duplicated `lvlOverride` for level 0 (a schema error Word may refuse) is removed
  (`duplicate_list_overrides_removed`).
- TIME fields are refreshed like DATE fields.
- `--author` sets Author and Last modified by (written in the saved file: after docxcompose,
  python-docx no longer saved Last modified by). Without an author both are blank, never the
  template's (`template_author_cleared`); created/modified are the conversion time, revision 1,
  last printed removed.
- GitHub-style Markdown: GitHub heading ids (`gfm_auto_identifiers`, so `#3-scope` links work);
  a "Contents" list of internal links is dropped when the template has a TOC
  (`manual_toc_dropped`, `--keep-manual-toc`); SVG figures use the PNG beside them
  (`svg_as_png`); `--h1-title` moves the first H1 to the title (`{title}` in `--set` values)
  and promotes the sections.
- `--drop-paragraph TEXT` removes template guidance for authors outside the body;
  `template_text_before_body` and a warning list what stays between the TOC and the body.
- `office-convert` SKILL.md documents all of it.
- Tests: `make_template.py --field-toc` builds a synthetic template with those traits;
  `selftest md2docx` checks `field-toc-rebuilt`, `toc-lists-heading-1`, `toc-field-code-kept`,
  `field-toc-fields-closed`, `author-guidance-dropped`, `cover-title-from-h1`,
  `github-anchors-resolve`, `svg-as-png`, `picture-not-cropped`, `template-bullets`,
  `bullets-under-numbers-nest`, `no-duplicate-level-overrides`, `time-field-refreshed`,
  `author-set` and `template-author-cleared-and-guidance-warned`.

## [0.1.1] - 2026-12-10

Fonts installed outside `/usr/share/fonts`.

- `env_detect` gives x2t OnlyOffice's own font index folder (its `fonts` folder, with
  `font_selection.bin`) as `font_dir` instead of `/run/host/fonts`. Before, x2t saw only
  `/usr/share/fonts` and drew fonts in `/usr/local/share/fonts` or `~/.local/share/fonts` with a
  substitute (text glued, e.g. "Aptoscanción"): this, not the Aptos font itself, was the "x2t
  garbles Aptos" issue. A newly installed font reaches x2t once OnlyOffice has been opened (it
  rebuilds the index on start); `office-convert` says so.
- `fidelity_check` (`missing_fonts`) no longer reports an installed font as missing when the
  document names it by its PostScript name (PowerPoint themes do, e.g. "BrandSans-Regular"), and
  escapes `-`, `:` and `,` for `fc-match` (it read "Name-Bold" as the family "Name" at size "Bold").
- `fidelity_check` refuses a file that is not an office package (e.g. the PDF of an export) with a
  clear message pointing at `oo_render`'s `text_kept`, instead of a `BadZipFile` traceback;
  `office-convert` says a PDF export needs no `fidelity_check`. Found in a real-run evaluation.
- Docs: `compat-matrix.md` and `sandbox.md` updated.
- Tests: `selftest` checks `fonts.x2t-sees-installed-fonts`, `fonts.postscript-name-installed` and
  `fidelity.pdf-refused-clearly`. `lang.internal-text-english` skips the gitignored `*-workspace/`
  folders where skill-creator keeps real-run evaluations.
- `CONTRIBUTING.md`: how to run the evals (`--scaffold`, tool grants) and why cases that must
  produce a document cannot pass in the `claude plugin eval` sandbox (no office apps, and on
  Claude Code 2.1.339 Bash cannot write to the run's workspace); `selftest` is the gate for
  conversions.

## [0.1.0] - 2026-12-07

First version.

- Shared base: `env_detect` (ArtCraft apps, OnlyOffice, LibreOffice, Document Builder, pandoc, uv;
  Flatpak sandbox folders; locale), `office-config` (configuration parsed, never executed),
  `mcp-launch` (four ArtCraft MCP servers confined to the project folder; falls back to a work
  folder the sandbox can see), `oo_render` (OnlyOffice x2t > LibreOffice > ArtCraft CLI, never
  overwrites the input), `fidelity_check` (parts, features and render text of original vs.
  result), `open_guard` (lock files and processes; never save over an open document), `soffice`
  (LibreOffice wherever it is installed).
- `office-convert`: `md2docx.py` (Markdown to Word on a full corporate template: cover, TOC with
  real page numbers, headers/footers, back cover), `docbuilder.sh` (ONLYOFFICE Document Builder
  install/update with SHA-256 check, throttled update check; `free` channel without watermark).
- Permission hook for read-only commands.
- Found while testing `office-convert` (iteration 2): `oo_render` detects text garbled by x2t (Aptos
  fonts) and falls back to the next engine with a `warning`; `fidelity_check` compares the
  documents' own text (ignoring cached field results), reports `fonts_missing`, and no longer
  reports a font-garbled render as lost text; `md2docx` gained `--lang`, adds pandoc's missing
  styles to its template copy (LibreOffice numbered body paragraphs under numbered headings) and
  repairs an invalid `w:zoom`. Tests: `selftest` sections `fonts` and `md2docx` (Microsoft 365-style
  template with numbered headings and a 3-page TOC).
- Found in iteration 3 of the `office-convert` tests: `fidelity_check` reports damage that keeps
  the text but shows later in .docx (`fields_changed`, `toc_titles_inside_page_fields`,
  `compat_mode`), as a LibreOffice save does; `oo_render` works with LibreOffice on paths with
  spaces (profile URL encoded); `open_guard` no longer reports its own calling shell as an app
  holding the file; `office-convert` gives the full path of `office-config`. Eval inputs: the
  template's TOC bookmarks exist, comment dates are fixed. Tests: `selftest` checks
  `fidelity.libreoffice-structure`, `openguard.ignores-own-shell`, rendering into a folder with
  spaces. `md2docx` keeps the run that closes the TOC field when the template puts it in the last
  TOC entry (without it the field swallowed the body on update, and the text checks saw no body).
  `oo_render` reports `accents_lost` when the PDF text layer drops diacritics (font-dependent,
  e.g. Cambria). Tests: `md2docx.fields-closed`, `fonts.accents-kept`,
  `fonts.accents-lost-reported`.
- Found in iteration 4 of the `office-convert` tests: `md2docx` renders again until the TOC page
  numbers stop moving (a TOC that grows by a page pushed the body down) and finds each heading by
  its whole line (repeated subheadings matched too early); `oo_render` keeps the engine with the
  best text when the text is garbled, and for fonts that split accented letters (Cambria) renders
  a temporary copy with LibreOffice and `Font:-ccmp` (same font, searchable PDF, `fixed`; retried when LibreOffice is busy, `fix_failed` with the
  reason otherwise);
  `fidelity_check` treats a missing compatibility mode as a downgrade; `check` reports the built-in
  docx skill's validator (`docx_validator`). Eval inputs: the Microsoft 365-style template is
  schema-valid apart from the intentional `w:zoom`; new case `office-convert-pdf-searchable-accents` (graded on keeping the document's fonts too).
  Tests: `md2docx.toc-matches-render`, `fonts.accents-fixed`, `fidelity.compat-mode-missing`.
- Skill `word`: review a .docx with tracked changes and comments, list what someone changed or
  commented, translate or rewrite keeping every run's format, compare two versions, change a
  document that is open elsewhere through a copy. `docx_ops.py` (dump / edit / export / import)
  edits only the XML that changes: everything else in the package is copied byte for byte, field
  codes and results and deleted text are never touched, only the words that differ are replaced
  (format kept), and an unchanged export/import gives back the same file. `check`; the hook
  auto-approves `docx_ops.py dump`. Evals: five cases (`word-*`, inputs from
  `evals/_inputs/make_word_inputs.py`). Tests: `word.*`.
- `fidelity_check` and `oo_render` understand tracked changes: a result with tracked edits is
  compared with its changes rejected (edits are not losses) and a render with markup is not taken
  for garbled text; `fidelity_check --text-changed` for translations and rewording; comments are
  no longer expected in a PDF's text; an accent-only loss in a short document is no longer
  mistaken for garbled text.
- Found in iteration 1 of the `word` tests: `docx_ops.py diff OLD NEW` builds the redline natively
  (word level; a figure such as `8.400` → `8.900` is one change; tables row by row and cell by cell
  instead of WordCraft's whole-table replacement) and checks that accepting every change gives NEW
  and rejecting every change gives OLD; `edit` keeps numbers with separators whole; `import` puts
  translated headings into the cached TOC entries and cross-references. Tests: `word.diff-*`,
  `word.numbers-whole`, `word.translate-toc-entries`.
- Skill `slides`: new decks from a Markdown outline in one pass (`md2deck.py`: DeckCraft over MCP
  on the corporate template's own layouts, with sections, speaker notes, tables, editable charts,
  diagrams drawn with native shapes, transitions, list builds, pictures with alt text and a
  credits slide; `--preview` contact sheet rendered by ONLYOFFICE via `deck_preview.py`);
  `pptx_fix.py` makes DeckCraft output clean for PowerPoint (PNG fallback for SVG, embedded chart
  workbook, no "Chart Title"); `images.py` searches Openverse and Wikimedia Commons for openly
  licensed pictures and fetches only what the user picks, with credits; `pptx_ops.py` reads a
  received deck and changes its text with minimal XML edits (only the words that differ, so the
  format around them stays). `check`; the hook auto-approves `pptx_ops.py dump` and
  `images.py credits`. An image line right after a list item is a picture, not part of the item.
  Tests: `slides.*`. `ooxmltext` skips speaker notes in rendered text.
- Found in iteration 1 of the `slides` tests: `md2deck` `timeline` and `cycle` diagrams failed on
  DeckCraft 0.20 ("no fill" now goes through `shape.fill`); new `stats` diagram (big-number
  tiles); diagram text sized to fit with word wrap; one-series charts show their values, without
  legend or value axis; `pptx_fix` gives charts a thousands separator and slide-sized text; decks
  without a template use the Slate theme; SKILL.md asks for one visual per slide instead of bullet
  lists and for `fidelity_check --text-changed` after intended text edits. Tests:
  `slides.md2deck-every-diagram-kind-and-readable-chart`.
- Found in iteration 2 of the `slides` tests: `pptx_ops.py edit` reports `already_replaced` (not
  an error) when an earlier edit in the list took the text, instead of `in_field_or_split`;
  SKILL.md says a footer on every slide usually lives on the master (`"where": "all"`) and that
  the credits slide is outside a requested slide count. Tests:
  `slides.edit-overlapping-edits-not-an-error`.
- Skill `sheets`: new workbooks from a YAML/JSON spec (`xlsx_build.py`: GridCraft over MCP; tables,
  totals rows, number formats, widths, frozen headers, conditional formats, validations, charts,
  defined names, page setup; every formula result stored and checked for errors; charts get theme
  colours and a date column as the category axis); received workbooks read and changed with
  minimal XML edits (`xlsx_ops.py dump/set/recalc/check`: values, formulas, find-and-replace in
  text cells; GridCraft recalculates on a copy and the results are stored as each formula's cached
  value; pivot tables, macros, charts and styles copied byte for byte; `calcChain` dropped and
  `fullCalcOnLoad` set); tables from PDF, .docx, HTML and CSV turned into a spec with locale-aware
  numbers, percentages, currencies, negatives in parentheses and dates (`tables_extract.py`).
  Shared `scripts/lib/mcpclient.py` (stdio MCP client for the ArtCraft apps). Hook: `xlsx_ops.py
  dump` and `tables_extract.py --list` auto-approved. Tests: `sheets.*`.
- Found in iteration 1 of the `sheets` tests: `oo_render` exported only the active sheet of a
  workbook with ONLYOFFICE (x2t needs a `spreadsheetLayout`); it now exports every visible sheet,
  each with its own print area. `xlsx_build` starts column, bar and area charts at zero, gives the
  value axis the plotted column's number format (or the chart's `axis: {min, max, format}`),
  drops the legend of single-series charts, prints every sheet one page wide by default, and
  `--preview P.png` renders the result (also `xlsx_ops.py preview`), cleaning up its temporary
  files. SKILL.md: tables taken from a document keep the document's figures (no recomputing).
  Tests: `sheets.render-every-sheet`, `sheets.preview`.
- Found in iteration 2 of the `sheets` tests: `xlsx_build` warns in `notes` when a row has more
  cells than its header (an unquoted comma in a YAML list splits a label); `tables_extract`
  stores percentages without float noise (-0.027, not -0.027000000000000003). Tests:
  `sheets.build-warns-wide-row`.
- Skill `pdf`: `pdf_ops.py` over PdfCraft (headless, staged copies, never overwrites): `info`,
  `merge` (page ranges, images), `pages` (keep, delete, order, rotate), `split`, `form`/`fill`
  (validated, read back, optional flatten), `place` (text, dates, checks and visual signatures on
  forms without fields, anchored to labels), `redact` (Spanish presets, dry run with masked
  examples, hidden data removed, result verified with `pdftotext` and the redaction audit),
  `audit`, `ocr` (ocrmypdf + tesseract, PdfCraft's English reader otherwise), `compress`, `pdfa`
  (Ghostscript embeds missing fonts), `number`, `watermark`, `export`, `preview`, and
  `protect`/`unlock`, which read the password from the user's own terminal. `check` reports
  OCR languages. `info`, `form` and `audit` auto-approved. Tests: `pdf.*`.
- Found in iteration 1 of the `pdf` tests: the `iban` preset finds IBANs written in groups (one
  checksum-validated expression per length; PdfCraft's own pattern and a greedy expression missed
  them); `--preset`, `--find` and `--regex` can be repeated; `place` puts image signatures as page
  content in a `box` or with a `width` (Fill & Sign images could not be sized); values the user
  gave may be repeated in the answer. Tests: `pdf.redact-spaced-iban-and-repeated-find`,
  `pdf.place-at-label-and-sized-signature`.
- Activation tests: `evals/triggers/queries.json` (38 queries in Spanish and English: each skill,
  near misses and competition with the built-in skills) and `run_triggers.py`, which runs each
  query through `claude -p` with the plugin installed and checks the first skill invoked. Found:
  `word` lost "write a cover letter as a .docx" to the built-in `docx` skill and `slides` lost a deck
  from a .docx to a web artifact; both descriptions now claim those cases. Result: 38/38.
- Tests: `scripts/selftest`, `tests/privacy_scan.sh` (also inside office documents).
