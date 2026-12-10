# Compatibility matrix

Measured on Linux (Flatpak apps) in December 2026. Versions: WordCraft 0.20.1, GridCraft 0.20.0,
DeckCraft 0.20.0, PdfCraft 0.23.2 (all alpha), ONLYOFFICE Desktop Editors 10.0.0, LibreOffice
26.8, ONLYOFFICE Document Builder 8.2.0. Re-measure when versions change; the routing in
`plugins/office-skills/references/common.md` §5 follows from these results.

## Agent interfaces

| App | MCP server (headless) | Tools | Notes |
|---|---|---|---|
| WordCraft | `wordcraft-cli mcp --automation-read-root D --automation-write-root D` | 18 (list_commands, execute, batch, inspect_document, render_page, save_document…) | exactly one root of each kind; `--connect` to a window not available yet |
| GridCraft | `gridcraft-cli mcp` (`--connect PORT` for a live window) | 22 (read/write_range, set_cell, evaluate_formula, insert_chart, create_table…) | no folder confinement flags |
| DeckCraft | `deckcraft-cli mcp --automation-read-root D --automation-write-root D` (repeatable) | 25 (add_slide, add_shape, insert_picture, insert_chart, export, render_slide…) | roots cannot be combined with `--connect` |
| PdfCraft | `pdfcraft-cli mcp --root D --compact` | 17 (core + tool_search/tool_call) | |
| ArtCraft Launcher gateway (`craft-ai-mcp`) | `craft-ai-mcp --stdio` | 4 meta tools | hidden behind a feature flag, and only sees apps installed by the launcher; apps installed as separate Flatpaks are invisible → not used |
| ONLYOFFICE Desktop | none | — | the converter `x2t` is used for rendering; editing by script needs Document Builder |
| ONLYOFFICE Document Builder | CLI `docbuilder script.docbuilder` | full document JS API | releases from 8.3 on stamp "Unregistered Version" on every saved document without a commercial licence; 8.2.0 (apt repository) does not |

## Round trip: open and save a real Microsoft 365 file (headless)

Checked with `fidelity_check` and an OnlyOffice render of original and result.

| File | App | Lost |
|---|---|---|
| docx white paper (tracked changes, comments, TOC) | WordCraft | 2/134 tracked insertions, 3/87 fields, 1 content control; pages and text identical |
| docx minutes (many tracked changes) | WordCraft | 16/18 fields (became static text), some tracked changes |
| docx, any | WordCraft `convert --update-fields` | SVG images (PNG fallback kept); DATE month names in English |
| pptx, 60 slides (animations, charts, SmartArt) | DeckCraft | 56/176 transitions; JPEG re-encoded |
| pptx (SVG, video with captions) | DeckCraft | every SVG (PNG fallback kept), `.vtt` captions |
| xlsx (pivot table, chart) | GridCraft | a defined name; pivot render text 93 % |
| xlsm (macros, comments) | GridCraft | nothing |
| xlsx (conditional formats, formulas) | GridCraft | a defined name |
| docx (Aptos, numbered headings, TOC, comment) | LibreOffice 26.8 save as .docx | no text or comment; TOC titles moved inside the PAGEREF fields (lost on the first field update), DATE picture rewritten as `d\ MMMM\ yyyy`, compatibility mode 14 → 12 |

**Consequence:** a file received from Microsoft 365 is never re-saved whole through an ArtCraft
app. Edit it with a minimal OOXML change (built-in skills, python-docx/openpyxl/python-pptx) or
ONLYOFFICE Document Builder, then run `fidelity_check`. ArtCraft apps are for new documents,
inspection, rendering and live work.

## Rendering engines (`oo_render`)

| Engine | Speed | Layout vs. Word | Notes |
|---|---|---|---|
| OnlyOffice `x2t` | ~1 s per document | closest | `m_sFontDir` must be OnlyOffice's own font index folder (its `fonts` folder, with `AllFonts.js` and `font_selection.bin`; rebuilt when the editors start): with `/run/host/fonts` it sees only `/usr/share/fonts` and draws fonts in `/usr/local/share/fonts` or `~/.local/share/fonts` (e.g. Aptos, corporate fonts) with a substitute, text glued; does not refresh fields (TOC, DATE) — Microsoft fonts tested render fine (Calibri, Cambria, Consolas, Candara, Corbel, Constantia, Arial, Times New Roman, Georgia, Verdana, Trebuchet MS, Courier New, Segoe UI) |
| LibreOffice headless | several s | good | separate user profile per run so it does not clash with an open LibreOffice; `oo_render` falls back to it when the x2t text is garbled |
| ArtCraft CLI (`convert`, DeckCraft `run --save`) | fast | depends on the alpha | last resort |

**Spanish and other accented text** (á é í ó ú, ñ, ç, ü, « », ¿ ¡, in body, tables, headings,
cover fields and file or folder names) goes through pandoc, md2docx, every engine and Word
untouched. Exception in PDFs: with Cambria, LibreOffice and OnlyOffice draw ü/ñ/é as base letter
plus mark (OpenType `ccmp`), so the page looks right but the PDF's text layer loses the accent
(copy and search give "Espana"); Aptos and Calibri keep it. LibreOffice accepts `Cambria:-ccmp` as
a font name, which switches the feature off: `oo_render` renders a temporary copy that way (same
font, searchable text) and reports `fixed`; with `--engine onlyoffice` it reports `accents_lost`.

## Markdown → Word with a corporate template (`md2docx.py`)

pandoc writes only the body with the template's styles; the template keeps its cover, TOC,
headers/footers, page numbering and back cover; cover placeholders come from the front matter;
the TOC is rebuilt from the template's own entry styles with page numbers taken from a render;
DATE fields are formatted in the document's language.

Real corporate template, 18 pages, 40 headings, 2-page TOC: 40/40 page numbers right, OOXML
schema validation passed. A synthetic template (`evals/_inputs/make_template.py`) is used by the
tests.

## pandoc with a custom reference document

pandoc does not add its own styles (FirstParagraph, Compact, BodyText…) to a custom reference
document. Word shows those paragraphs as Normal, but LibreOffice may apply the heading numbering
of a template with numbered headings to them (numbered body paragraphs and table cells, 3× the
pages). `md2docx` adds the missing styles, without formatting, to its copy of the template.

## Built-in Anthropic skills (`docx`, `xlsx`, `pptx`, `pdf`)

They work without Microsoft 365 (Python libraries + LibreOffice) and include an OOXML schema
validator that is a good final gate. They expect `soffice` on `PATH`: with a Flatpak LibreOffice,
copy `plugins/office-skills/scripts/soffice` to `~/.local/bin/` (see `docs/sandbox.md`).

## DeckCraft as a deck builder (slides skill)

`md2deck.py` drives the DeckCraft MCP server (headless) on a copy of the template, so the
layouts, master, theme and footers come from the template itself. What DeckCraft 0.20.0 writes
that PowerPoint or ONLYOFFICE handle badly, and what the skill does about it:

| DeckCraft output | Effect | Handling |
|---|---|---|
| Inserted SVG embedded alone (no PNG) | older PowerPoint and some viewers show nothing | `pptx_fix.py` adds the PNG fallback (`asvg:svgBlip` extension), rendered with rsvg-convert or Inkscape |
| Chart with a literal "Chart Title" and no embedded workbook | wrong title; "Edit Data" fails in PowerPoint | `pptx_fix.py` removes the default title and embeds a workbook built from the chart caches |
| `add_shape` with `fill: "none"` | rejected (`invalid parameters for shape.fill`) | md2deck creates the shape, then `shape.fill {none: true}` |
| Charts: no text size, `General` number format | 10 pt labels, `38400` | `pptx_fix.py` adds 14 pt chart text and `#,##0` for whole numbers |
| SmartArt (`insert.smartArt`) | schema-valid, but ONLYOFFICE x2t cannot open the deck | not used: diagrams are drawn with native shapes |
| Re-saving a received deck | drops transitions, some animations and SVG | received decks are edited with `pptx_ops.py` (minimal XML) |

Transitions, list builds by paragraph, speaker notes, sections, tables, alt text and proofing
language survive a DeckCraft save and render in ONLYOFFICE.

## GridCraft as a workbook builder and calculator (sheets skill)

`xlsx_build.py` drives the GridCraft MCP server (headless); `xlsx_ops.py` edits received workbooks
as XML and uses GridCraft only to calculate, on a copy. GridCraft 0.20.0:

| GridCraft behaviour | Effect | Handling |
|---|---|---|
| Saved .xlsx stores every formula's result (`<v>`), tables, charts, defined names, validations, conditional formats | viewers and libraries read real results | relied on |
| `read_range` on an opened Microsoft 365 workbook | computes 463 `COUNTIFS` over 4,880 rows in under a second, same results as Excel's cache | `xlsx_ops.py recalc/check` |
| Re-saving a received workbook | can drop a defined name (round trip above) | received workbooks: `xlsx_ops.py set` (minimal XML edit; pivot tables, macros, charts copied byte for byte) |
| Charts get `c:style val="1"` | Excel and ONLYOFFICE draw them in greys | `xlsx_build` sets style 2 (theme colours) unless a series has its own fill |
| A date column at the left of a chart range | charted as one more series (axis 1900–2036) | `xlsx_build` turns it into the category axis with the column's date format |
| Integral results come back as floats (`25.0`) | stored as `25.0` | stored as integers |
| No command for a chart's axis scale or number format | auto axis may not start at zero | `xlsx_build` sets `c:min`/`c:max`/`c:numFmt` after saving |

ONLYOFFICE x2t (`oo_render`) exports only the active sheet of a workbook to PDF unless the task
carries `{"spreadsheetLayout":{"ignorePrintArea":false}}`; with it, every visible sheet is
exported with its own print area and page setup, and hidden sheets stay out.


## PdfCraft as the PDF engine (pdf skill)

`pdf_ops.py` drives the PdfCraft MCP server (0.23.2, headless) on a staged copy and checks every
result with poppler. Findings:

| PdfCraft behaviour | Effect | Handling |
|---|---|---|
| `redact_apply` removes text, images and vectors under each mark and fails if anything readable remains; `doc_audit_redactions` finds covers over extractable text | real redaction, checkable | `redact` also re-extracts the text with `pdftotext` and checks every matched string is gone |
| `redact_mark pattern: phone` | matches US numbers only | `phone-es` preset (regex); DNI, NIE, CIF, NSS presets; IBAN with checksum (`validate: iban`) |
| Text placed beyond the page edge stays extractable (`doc_hidden_info` → hidden text) | data nobody sees still leaks | `redact` removes hidden text, layers, metadata and private data by default |
| `ocr_status`: built-in `ocrs` engine has English only; a host `tesseract` is invisible to the Flatpak app | Spanish scans read badly | `ocr` uses host `ocrmypdf` + tesseract when installed, PdfCraft otherwise (English) |
| `pdfa_convert` cannot embed missing fonts (base-14 Helvetica) | PDF/A verify fails (6.2.11.4) | Ghostscript `-dPDFA` first, then `pdfa_convert`: compliant |
| `doc_header_footer` numbers only the pages it marks | skipping the cover gives "1 of 3" on page 2 | `number --skip-first` sets `start_number` 2 |
| `doc_combine` needs two inputs; `page_extract` keeps the order given | — | reorder/subset with `page_extract` |
| `fill_sign_add` + `doc_save flatten_fill_sign` | text, dates, checks and drawn or image signatures baked into a form without fields | `place`, anchored to labels found with `text_find` |
| `doc_protect`/`doc_open` take passwords as arguments | a password would pass through the conversation | `protect`/`unlock` read it from the user's terminal (`/dev/tty`) and refuse without one |

## Open questions

- GridCraft PDF export (`gridcraft-cli convert … .pdf`) quality vs. x2t.
- How ONLYOFFICE Desktop marks an open file (lock file vs. process only) — `open_guard` covers both.
