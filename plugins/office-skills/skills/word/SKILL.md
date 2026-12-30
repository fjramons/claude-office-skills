---
name: word
description: Review, correct, translate, compare and safely edit Word documents (.docx) with the local tools, keeping everything the document had (fields, TOC, headers, content controls, comments, styles). Use it whenever the user wants a .docx proofread or corrected as tracked changes or comments, wants to know what someone changed or commented in a document, wants two versions compared (a redline), wants a .docx translated keeping its format, wants a date, name or figure changed across a document they received, or wants a new Word document written (a letter, cover letter, report, memo, procedure) that is not Markdown on a template; it is the first choice for any .docx work on this machine, ahead of the generic docx skill — even without saying "Word", e.g. "write me a cover letter as a .docx", "hazme una carta en Word para el banco", "review this contract and suggest changes", "what did my colleague change?", "compare v1 and v2", "translate this report to English keeping the format", "revísame este contrato con control de cambios", "¿qué ha cambiado mi compañero en el informe?", "compárame estas dos versiones", "tradúcelo al inglés sin perder el formato", "cambia la fecha de entrega en todo el documento". For Markdown → Word on a corporate template, PDFs and format conversions use office-convert.
---

# word

Work on .docx files without breaking them. A document received from Microsoft 365, a client or
a colleague is never re-saved whole by another app (they drop fields, content controls, tracked
changes): it is changed with **minimal XML edits** (`docx_ops.py`), and every result is checked
with `fidelity_check`. Shared rules (language, configuration, first run, open documents,
routing, lessons): `${CLAUDE_PLUGIN_ROOT}/references/common.md` — read §1 and §4 before the
first write in a session, §3 on first use.

| Script | Use |
|---|---|
| `"${CLAUDE_SKILL_DIR}/scripts/check"` | status: uv, WordCraft, render engines, author name, validator |
| `uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/docx_ops.py" dump FILE [--json]` | read: paragraphs with style, fields, tracked changes, comments |
| `… docx_ops.py edit FILE EDITS.json -o OUT [--track] [--author NAME]` | find/replace, new paragraphs and comments, optionally as tracked changes |
| `… docx_ops.py export FILE -o SEG.json` / `import FILE SEG.json -o OUT` | rewrite or translate the text, keeping every run's format |
| `… docx_ops.py diff OLD NEW -o OUT [--author NAME]` | redline of two versions as tracked changes |
| `"${CLAUDE_PLUGIN_ROOT}/scripts/open_guard" FILE` | is a file open in another app? |
| `"${CLAUDE_PLUGIN_ROOT}/scripts/fidelity_check" ORIGINAL RESULT [--text-changed]` | what was lost |
| `"${CLAUDE_PLUGIN_ROOT}/scripts/oo_render" IN OUT.pdf` | render to look at the result |
| `"${CLAUDE_PLUGIN_ROOT}/scripts/office-config" …` | settings (`OFFICE_AUTHOR`); not on the PATH |

Start with `check` (auto-approved). If `office-config setup-status word` says `pending`, follow
common.md §3 (quick path when `STATUS ok`). `dump` is auto-approved too: use it freely.

## Always

- **Never write over the user's file.** Results go to a new file next to it:
  `<name> (reviewed).docx`, `<name> (EN).docx`, `<name> (comparison).docx`… with the suffix
  in the user's language, or the name they ask for. Even when asked to change "the document", write the new
  file and say so, unless they explicitly want the original replaced.
- **Before writing, run `open_guard`** on the original and on the output name. When either is
  open (exit 3), **do not touch it**: write `<name>.claude.docx` instead, tell the user which
  app has the file open, and ask them to close it and replace, or compare (common.md §4). Do not
  wait or retry silently.
- **Authorship** is automatic: `edit`, `import` and `diff` set Last modified by, the modified date
  and revision + 1 (Author and creation date stay: they belong to whoever created the file), and
  sign tracked changes and comments, with the user's identity for the document's organisation
  (`office-config identity resolve --doc FILE`; the result says `last_modified_by` and
  `editor_source`). Office looks that exact directory name up ("Jane Doe (ABC1 R)") to show the
  person's card and e-mail, so a git or personal spelling shows an incomplete author. If the
  result warns that there is no identity, offer `office-config identity learn <a file they saved
  with that work account> [--email-from-git <a repository of that organisation>]` instead of
  guessing a name; `--editor`/`--author` override it, `--no-touch-props` leaves the properties.
- After writing: `fidelity_check ORIGINAL RESULT` must be `RESULT_OK` (see §5), then report what
  was done in the user's language. For anything visual, render one page and look at it.

## 1. Read a document, list changes and comments

```bash
uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/docx_ops.py" dump "doc.docx"
```

One line per paragraph `[part index] (style) text`, with `fields: DATE TOC…` and
`changes: [-deleted-] {+inserted+}`, then every tracked change (type, author, date, text) and
every comment (author, date, the text it is anchored on, the comment). Text shown is the
current text (deleted text only in `changes`); field results (TOC entries, dates, page numbers)
are not shown as text.

To answer "what did X change?": group the tracked changes by paragraph and explain each in plain
words ("changed the deadline from 15 March to 30 April", not the raw del/ins pairs); list the
comments with who wrote them and on which words. Changes made **without** tracking cannot be
seen in one file: ask for the previous version and compare (§4).

## 2. Review and correct (tracked changes, comments)

1. `dump` the document and read it whole.
2. Write the edits as JSON (a list; one object per change) **with the Write tool**, in a file of
   its own, not with a heredoc or `>` in the command that runs `docx_ops.py`: quotes and accents
   break easily inside a long shell line, and permission rules or hooks may refuse a command that
   both writes a file and names the plugin's scripts.

   ```json
   [{"find": "will deliver the draft report before", "replace": "will deliver the final report before"},
    {"find": "30 day", "replace": "30 days", "occurrence": "all"},
    {"find": "15 March 2026", "comment": "Has the client confirmed this date?"},
    {"find": "Clause 4", "replace": "Clause 5", "comment": "The numbering jumps from 3 to 5."}]
   ```

   - `find` is literal text as `dump` shows it, inside one paragraph. Give enough words to make
     it unique; an ambiguous match is refused (`"occurrence": N` or `"all"` to choose).
   - Only the words that differ between `find` and `replace` change; the rest keeps its own
     format (bold, links) and is not marked as changed. `"whole": true` replaces the whole match.
   - `comment` alone anchors a comment; with `replace` it explains the change.
   - Write the edits and comments in the document's language.
   - **New paragraphs** (a clause, a subsection, more bullets) go after an existing one, also when
     the document already has other people's tracked changes, which stay as they are:

     ```json
     [{"after": "last words of the paragraph before", "comment": "optional, on the first new one",
       "paragraphs": [{"text": "Risks", "style": "heading 2"},
                      {"text": "Supplier delays.", "like": "text of a bullet in the same list"}]}]
     ```

     `like` copies style, numbering and letter format from the paragraph that contains that text:
     prefer it to `style` for body text and lists, so that the new text matches its neighbours. A
     numbered list renumbers itself; numbers typed by hand and references to them do not: check
     them. Put paragraphs that go together in one object, in order. It does not add tables or images.
3. Run it — `--track` whenever someone else will review or accept the changes (the default for
   "review", "suggest", "correct", in any language):

   ```bash
   uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/docx_ops.py" edit "doc.docx" edits.json \
     -o "doc (reviewed).docx" --track
   ```

4. Read the report: `RESULT_ERROR` with `problems` means some edits were not applied (the file is
   still written with the others): `not_found` (check the exact text with `dump`), `ambiguous`,
   `in_field_or_deleted` (the text is a field result such as a TOC entry or a date, or already
   deleted: change its source — the heading, the field — instead), `style_not_found` (it lists the
   document's styles), `like_not_found`, `section_break` (anchor on the paragraph before). Fix the JSON and run it again
   on the **original**, never on the output.
5. `fidelity_check` (tracked edits are compared with the changes rejected, so they are not
   losses), then a summary for the user: how many changes and comments, the important ones in
   one line each, and how to see them (Review → Track changes in Word or ONLYOFFICE).

Untracked edits (the user wants the change made, not proposed: "change the date", "replace the
client's name"): the same `edit` without `--track`. The text changes on purpose, so check with
`fidelity_check ORIGINAL RESULT --text-changed`, and `dump` the result to confirm every
occurrence was changed and nothing else was.

## 3. Translate or rewrite keeping the format

1. Export the text: `docx_ops.py export "doc.docx" -o seg.json`. Each segment is the text of a
   group of runs; `[[n]]…[[/n]]` marks text with a different format (bold, italics, a link's
   style) from the rest of the segment.
2. Write a copy of `seg.json` with every `text` translated (keep `id`s), with the Write tool (as
   the edits in §2). Keep each `[[n]]…[[/n]]`
   pair around the words that carry that format in the translation (the pair may move:
   "the [[1]]final report[[/1]]" → "le [[1]]rapport final[[/1]]"); keep tabs (`\t`) and line breaks
   (`\n`); leave names, codes, references and figures as they are; adapt number and date
   formats only if the user asks. For long documents, translate the JSON in chunks but keep
   one output file.
3. Import into a new file: `docx_ops.py import "doc.docx" seg-xx.json -o "doc (EN).docx"
   --update-fields-on-open`. Headers, footers, tables, text boxes and notes are included;
   comments are not. TOC entries and cross-references that show a heading get the translated
   heading (`toc_and_ref_entries_updated`); with `--update-fields-on-open` Word also refreshes
   page numbers when the file is opened (it asks the user; tell them to accept).
4. `fidelity_check "doc.docx" "doc (EN).docx" --text-changed` (the text changed on purpose; only
   structure counts), render page 1 and a body page and look at them.
5. Tell the user what was not translated: fixed text inside images, DATE fields (they follow
   the document's language settings), comments.

## 4. Compare two versions (redline)

```bash
uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/docx_ops.py" diff "v1.docx" "v2.docx" \
  -o "<name> (comparison).docx" --author "<who made v2, or the author name>"
```

The result is the **newer** version with every difference from the older one as tracked
changes: word level inside paragraphs (a figure is one change: `8.400` → `8.900`), tables row by
row and cell by cell, added and removed paragraphs and rows. It checks itself: `verified` says
whether accepting every change gives v2 and rejecting every change gives v1 — both must be
`true`. The fidelity check of a comparison is `fidelity_check OLD COMPARISON` (the older
version: tracked changes are compared rejected). Then `dump` the comparison and summarise the changes for the user in plain words,
grouped by section; report only what `dump` shows as changed (everything else is identical).

- `headers_footers_differ` lists headers/footers whose text changed (they are not marked):
  tell the user. Formatting-only changes, notes and comments are not compared.
- A version with tracked changes of its own is refused: list those changes with `dump` and ask
  the user to accept or reject them in Word or ONLYOFFICE (saved as a copy) before comparing.
- WordCraft's `review.compare` is a fallback only: it marks a whole table as deleted and
  reinserted when one cell changes.

## 5. Checks before handing over

- `fidelity_check` must be `RESULT_OK`. With `--track` it compares the documents with every
  tracked change rejected; with `--text-changed`, text loss is not counted. Any `lost` entry
  (fields, comments, content controls, headers…) is a real problem: do not hand over; redo the
  step on the original.
- `gained` comments / tracked insertions / deletions are the edits themselves.
- Schema validation, when `check` lists `docx_validator`:
  `uv run --with defusedxml --with lxml python3 "<docx_validator>" OUT.docx` (run it from the
  folder two levels above the validator). Run it on the original too: only errors the original
  does not have are yours to fix; the others came with the file (mention them only if asked).
- `oo_render` shows tracked changes as markup (deleted text struck through): that is expected.

## 6. New documents

- From Markdown or notes, with or without the company template: **office-convert** (md2docx
  keeps the template's cover, TOC and headers).
- A document built by layout (a form, a letter with a letterhead, a table-heavy sheet) with no
  Markdown source: WordCraft through its MCP tools (`new_document`, `execute`/`batch`,
  `inspect_document`, `render_page`, `save_document`); the built-in `docx` skill is the
  fallback. Render it and look at it before handing over.
- WordCraft is alpha: never use it to re-save a document someone else made (it drops some
  fields and tracked changes); for those, `docx_ops.py` or ONLYOFFICE Document Builder
  (office-convert §5).
