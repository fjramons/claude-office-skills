---
name: pdf
description: Work on PDF files with the local tools (PdfCraft headless, poppler, ocrmypdf) — join PDFs and images into one, pick, reorder, rotate, delete or extract pages, split by pages, bookmarks or size, fill PDF forms (fields or plain printed forms with no fields, including a date and a visual signature), redact personal data for real (emails, phones, DNI/NIE, IBAN, cards, names) and prove it can no longer be read, check whether black boxes or highlights really hide the text, OCR scanned documents in Spanish or English, read photos and poor scans (receipts, tables) into Markdown with a local model, compress, convert to PDF/A, add page numbers or a watermark, export to Word or Markdown, and password-protect or unlock without Claude ever seeing the password. Use it whenever the user mentions a PDF or a scan and wants something done to it — even without saying "PDF", e.g. "join these invoices into one file", "fill in this application form with my data", "black out the DNI and the account number before I send it", "make this scan searchable", "únemelos en un solo PDF", "quítale la página 3", "rellena este formulario con estos datos", "tacha los datos personales antes de mandarlo", "pásale OCR a este escaneo", "saca los datos de esta foto del tique", "comprime este PDF para enviarlo por correo", "ponle número de página", "ponle contraseña". For PDF tables into Excel use sheets; for a new document exported to PDF use word or office-convert.
---

# pdf

PDF work with PdfCraft (headless, on a staged copy), checked with poppler (`pdfinfo`, `pdftotext`,
`pdftoppm`). Shared rules (language, configuration, first run, open documents, routing, lessons):
`${CLAUDE_PLUGIN_ROOT}/references/common.md` — read §1 and §4 before the first write in a
session, §3 on first use.

| Script (quote the paths: they may contain spaces) | Use |
|---|---|
| `"${CLAUDE_SKILL_DIR}/scripts/check"` | status: PdfCraft, poppler, OCR languages, Ghostscript |
| `uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/pdf_ops.py" info FILE` | pages, size, metadata, encryption, form, scanned pages |
| `… pdf_ops.py form FILE` / `audit FILE` | list a form's fields / find fake redactions and hidden data (read-only) |
| `… pdf_ops.py merge -o OUT A.pdf "B.pdf#2-4" scan.jpg` | join files (and some pages of them) in order |
| `… pdf_ops.py pages FILE -o OUT --keep/--delete/--order P --rotate P=90` | pick, drop, reorder, rotate pages |
| `… pdf_ops.py split FILE OUTDIR --every N / --before P / --ranges P P / --bookmarks / --size-mb X` | cut into several files |
| `… pdf_ops.py fill FILE DATA.json -o OUT [--flatten]` | fill a form that has fields |
| `… pdf_ops.py place FILE ITEMS.json -o OUT` | write on a form without fields: text, date, check, visual signature |
| `… pdf_ops.py redact FILE -o OUT --preset … --find … [--dry-run]` | remove personal data for good, then verify |
| `… pdf_ops.py ocr FILE -o OUT [--lang spa+eng]` | make a scan searchable |
| `… pdf_ops.py extract FILE -o OUT.md [--tables] [--careful] [--pages P]` | read a photo or a poor scan into Markdown (optional local model) |
| `… pdf_ops.py compress / pdfa / number / watermark / export FILE -o OUT` | smaller file, PDF/A, page numbers, watermark, .docx/.md/.txt |
| `… pdf_ops.py preview FILE P.png [--first N] [--pages N]` | look at pages |
| `… pdf_ops.py protect / unlock FILE -o OUT` | password: **the user runs these** in their own terminal |
| `"${CLAUDE_PLUGIN_ROOT}/scripts/open_guard" FILE` | is a file open in another app? |

`…` stands for `uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/pdf_ops.py"`;
`pdf_ops.py --help` documents every option. Start with `check` (auto-approved). If
`office-config setup-status pdf` says `pending`, follow common.md §3 (quick path when
`STATUS ok`; with `STATUS degraded`, tell the user the `hints` line, e.g. OCR limited to English
until they install `ocrmypdf` and their tesseract language). Every command ends with a
`RESULT_OK {json}` or `RESULT_ERROR {json}` line: read it, and tell the user what it means in
their language. `info` and `audit` first, almost always: they say whether the file is scanned,
encrypted or a form, which decides everything else.

## Always

- **Never write over the user's file.** Every command writes a new file (`-o`) and refuses an
  existing one. Name it in the user's language next to the original: `<name> (combined).pdf`,
  `<name> (redacted).pdf`, `<name> (filled).pdf` → `(unido)`, `(censurado)`, `(relleno)` for a
  Spanish speaker. Run `open_guard` on the output name first (common.md §4).
- **Passwords never pass through you.** Do not ask for one, do not put one in a command, a file
  or a JSON. For an encrypted PDF (`info` says `encrypted: yes`) or a request to protect one,
  give the user the exact command to run in their own terminal (in Claude Code they can also
  type it after `!`), where the script asks for the password without echoing it:
  `uv run -q --script "<skill>/scripts/pdf_ops.py" unlock "<file>" -o "<file> (unlocked).pdf"`.
  Then carry on with the unlocked copy, and remind them to delete it when done if the content is
  sensitive. Certificate (digital) signatures are the same: the user signs in PdfCraft
  (Sign ▸ Certificate) or their usual tool (AutoFirma, Adobe); you can prepare everything before.
- **Personal data stays out of the conversation.** Results show masked examples (`12*****8Z`);
  do not print back in full the data you found in documents, and do not put it in file names.
  Values the user gave you to write may be repeated so they can check them.
- **Look before handing over** anything visible (placed text, a signature, redaction boxes,
  rotated pages, numbering): `preview FILE P.png` with P.png in your scratchpad, then read the
  image. Leave nothing behind in the user's folder but the result.
- Say what you made in the user's language: the output path, pages, what changed, and anything
  left for the user (a password to set, a certificate signature, a page you could not read).

## 1. Read and extract

- `info`: pages, page size, metadata, form, encryption, and `scanned_pages` (no text: OCR first,
  §5). `pdftotext -layout FILE -` prints the text (fine for reading and quoting).
- Tables into Excel: the **sheets** skill (`tables_extract.py`). To Word for editing:
  `export -o OUT.docx` (headings, bold, tables inferred; tidy it with the **word** skill — a PDF has
  no real paragraphs). `.md`, `.html`, `.rtf`, `.txt` too.
- Images inside: `pdfimages -png FILE <scratch>/img` (poppler), then pick what the user needs.

## 2. Pages: join, pick, reorder, split

- `merge -o OUT a.pdf b.pdf "c.pdf#1-3,7"` — inputs in order; `#` takes some pages (also
  reversed, `#5-1`). Images (JPEG, PNG, TIFF…) and `.txt` become pages. Form fields with the same
  name in two inputs are renamed (`renamed_fields`); `--field-conflicts merge` makes them one.
  Bookmarks are kept, one entry per input. A single image or `.txt` is simply converted to PDF.
- `pages FILE -o OUT`: `--keep 1-3,8`, `--delete 2,5-`, `--order 3,1,2` (also a subset),
  `--rotate 2,4=90 7=180` (positive = clockwise; page numbers are the original ones).
- `split FILE OUTDIR`: `--every 1` (one file per page), `--before 4,9`, `--ranges 1-3 4-10 11-`,
  `--bookmarks` (one file per chapter, named after it), `--size-mb 9` (for email limits). Files
  are `<name>-partK.pdf`; rename them meaningfully if the user cares.

## 3. Forms

**With fields** (`info` → `form: AcroForm`; `form FILE` lists them):

1. Map the user's data to field names; for check boxes `true`/`false`, for radio groups and
   lists one of `options`. Ask for anything required (`required: true`) that you do not have.
2. `DATA.json` = `{"field name": "value", "check": true, "province": "Seville"}` →
   `fill FILE DATA.json -o OUT`. Unknown names, read-only fields and values not in a list are
   refused before anything is written; the result is read back.
3. `--flatten` bakes the values into the page (no longer editable): do it when the form is going
   to be sent or printed, not when the user may still change it. Ask if unclear.

**Without fields** (a printed form turned PDF, `form` count 0): `place FILE ITEMS.json -o OUT`.

```json
[{"after": "Full name:", "text": "Jane Doe"},
 {"after": "ID number:", "text": "12345678Z", "nth": 2},
 {"after": "Date:", "type": "date", "format": "dd/mm/yyyy"},
 {"after": "I accept the terms", "type": "check", "dx": -150},
 {"page": 2, "box": [330, 640, 530, 720], "type": "signature", "image": "/path/to/signature.png"}]
```

- `after` puts the item to the right of a label found in the text (`dx`, `dy` in points to move
  it; `nth` picks a repeated label; `page` limits the search). `at` is `[x, y]` in points from
  the top-left of the page (A4 is 595 × 842). The preview is 60 dpi: 1 point ≈ 0.83 pixels.
- `type`: `text` (default; `font_size`, default 10), `date` (today), `check`, `cross`, `dot`,
  `signature` / `initials` with `image` (a PNG/JPEG of the user's signature, theirs to give) or
  `text` (drawn in a script font). Everything is baked into the page.
- An image signature goes in a `box` `[x0, y0, x1, y1]` (top-left points; fitted and centred,
  proportions kept) — use the form's signature box, a little inside its border — or at `at`/`after`
  with a `width` in points (default 150; about 4–6 cm suits most forms).
- A scanned form (`scanned_pages`) has no text to anchor to: OCR it first, or use `at`.
- Then `preview` and fix positions (a value that runs over a line, overlaps a label, a box
  missed) by adjusting `dx`/`dy`/`at` and writing a new output.

A **visual** signature is an image or drawn name, not a legal electronic signature: say so when
the document needs a certificate signature (official forms, contracts), and leave that step to
the user (see Always).

## 4. Redaction (remove personal or confidential data)

Black boxes drawn on top hide nothing: the text below can still be copied. `redact` deletes the
text, images and drawings under each mark, removes hidden data (metadata, hidden text and
layers, private application data) and then verifies the output.

1. **Dry run first:** `redact FILE --preset email phone-es dni nie iban --find "John Smith" --dry-run`.
   Presets: `email`, `phone-es` (Spanish numbers, with or without +34), `dni` (letter checked),
   `nie`, `cif`, `iban` (checksum checked), `card` (Luhn), `nss`. `--find` takes exact text
   (case ignored; repeat `--find` or give several values) — names, addresses, a case number;
   add the variants the document uses
   (`J. Smith`, `SMITH, JOHN`). `--regex` takes a Rust-syntax regular expression.
2. Tell the user what will go (counts per kind, masked examples) and anything you think is
   missing (a name in a signature block, data in a table); agree the list.
3. Apply: same command with `-o OUT` instead of `--dry-run`. `RESULT_OK` means: every match is
   gone from the text, nothing covered-but-readable is left (`audit_findings` empty) and hidden
   data was removed (`hidden_removed`). `RESULT_ERROR` with `still_readable` means **do not hand
   the file over**: add the missing variants and redact again from the original.
4. `preview` the pages with marks and look: boxes in the right places, nothing else covered.
5. Data inside **images** (a scanned page, a photo of an ID) is not text: OCR the file first
   (§5) so the words can be found — the image area under each mark is removed too — and check the
   preview carefully. Say what could not be checked.

"Is this PDF safely redacted?" / "can they see what's under the black boxes?": `audit FILE`
(read-only). `fake_redactions` > 0 means the covered text can still be copied: offer `redact`.

`--keep-hidden` skips removing metadata and hidden content (only when the user needs them).

## 5. OCR (scans)

`ocr FILE -o OUT` adds an invisible text layer so the scan can be searched, copied and redacted;
the page images stay as they are. The language defaults to the user's (Spanish → `spa+eng`);
`--lang` sets another (`eng`, `fra`, `spa+cat`…). Pages that already have text are skipped
(`--force` redoes them). With `ocrmypdf` installed it also straightens and turns pages; without
it PdfCraft's built-in reader works for English only, and the script says what to install for
other languages. Check `pages_still_without_text` and read a sample of the text: OCR mistakes in
names and figures are common, so mention that if the user will rely on them.

### Photos, low resolution, tables in a scan: `extract`

tesseract is right for clean scans, and the only one that makes a searchable PDF. It breaks down
on phone photos (shadow, perspective), fax-quality pages and close-set figures: it drops cells and
misreads digits. If the content is what the user wants (not a searchable file), and `check` shows
a model in `extract`, use it there; it also takes a JPEG or PNG directly. Everything runs on this
computer, which matters for payslips, bank or medical papers.

- `--tables` when the page has tables: a second reading, by cells, goes under the text of each
  page. Take columns from it, because the plain text does not show an empty cell and the values after it seem
  to move one column. Without tables leave it out: it turns two text columns into a table.
- `figures_to_check` lists figures of the tables missing from the first reading. Look at those on
  the page image and settle them. An empty list is a good sign, not proof: it is the same model twice.
- `--careful` uses the second model (`extract_careful` in `check`), several times slower: for a
  page that came out doubtful, not for a batch.
- `pages_incomplete` means the reading was cut or got stuck repeating: do not use those pages as
  they are; retry with `--careful` or look at the page yourself.
- A language model's mistakes look plausible (a surname, a comma), unlike tesseract's garbage. Tell
  the user it was read by a model, compare totals or key figures with the image, and say which you
  could not confirm. Handwriting and stamps have not been measured.

No model configured (`extract` empty in `check`): it is optional, so carry on with `ocr`, or read the
page image yourself. If the user wants it, they need llama.cpp and a vision GGUF with its mmproj
(GLM-OCR, MIT, 1.4 GB, from `ggml-org/GLM-OCR-GGUF`); download only after a yes, then
`office-config set PDF_OCR_MODEL …` and `PDF_OCR_MMPROJ …` (`PDF_OCR_CAREFUL_MODEL` / `_MMPROJ`
for the second one).

## 6. Size, PDF/A, numbering, watermark

- `compress FILE -o OUT` (images resampled to 150 ppi, fonts and duplicates merged); `--mobile`
  goes further (96 ppi). Report before/after sizes; a file of text and vectors barely shrinks —
  say so instead of trying harder. If it must fit a limit, `split --size-mb`.
- `pdfa FILE -o OUT [--level 2b|3b]` for archiving or e-administration: converts and verifies;
  fonts that are not embedded are embedded with Ghostscript first (the file is rewritten: check
  forms and links). `RESULT_ERROR` lists the rules still broken.
- `number FILE -o OUT --format "Page <<1>> of <<n>>" [--skip-first] [--where footer_right]`
  (`<<1>>` page, `<<n>>` count; also dates such as `<<dd.mm.yyyy>>` and Bates
  `<<Bates Number#6#1#PREFIX#>>`). Write the format in the user's language.
- `watermark FILE "DRAFT" -o OUT [--opacity 0.15] [--pages 1-3]`.

## 7. Checks before handing over

- RESULT_OK; for redaction, `still_readable` and `audit_findings` empty.
- `info` on the output: page count as expected, not encrypted unless asked.
- Preview looked at for anything placed, redacted, rotated or numbered.
- The reply says where the file is, what was done, and what is left to the user.

## Lessons (from use)

- PdfCraft's `phone` redaction pattern is for US numbers; Spanish numbers need `phone-es`.
- PdfCraft's `iban` pattern misses IBANs written in groups; the `iban` preset uses one
  checksum-validated expression per length instead.
- Fill & Sign images cannot be sized; `place` puts image signatures as page content in a box.
- PdfCraft's built-in OCR reads English only; other languages need ocrmypdf + tesseract.
- PdfCraft cannot embed missing fonts, so PDF/A of such files fails without Ghostscript.
- Page numbers on all pages but the first must start at 2 (`--skip-first` does it): PdfCraft
  counts only the marked pages.
- Flatpak apps have a private `/tmp`: `pdf_ops` stages copies in the work folder instead.
