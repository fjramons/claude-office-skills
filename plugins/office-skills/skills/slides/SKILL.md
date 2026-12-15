---
name: slides
description: Make and change PowerPoint presentations (.pptx) with the local tools — new decks from a script, notes, a report or any documents, on the user's corporate template (its layouts, master, logo and colours) or a clean theme, with speaker notes, charts, tables, diagrams, openly licensed photos credited automatically, SVG artwork and animations; plus reading, correcting and updating decks received from Microsoft 365 without breaking them. Use it whenever the user wants a presentation, deck, slides or a PowerPoint, wants a document or outline turned into slides (when the source is an office file — .docx, .pdf, .xlsx, .md — or the deck is for a meeting, they get a .pptx they can open, present and edit in PowerPoint or ONLYOFFICE), wants a received .pptx read, summarised, corrected or updated (a figure, a date, a name on every slide), or wants pictures, a chart or an animation in a deck — even without saying "PowerPoint", e.g. "make me a 10-slide deck from this report", "turn these notes into a presentation with our template", "put a photo of a data centre on slide 3", "change 2025 to 2026 in the whole deck", "hazme una presentación a partir de este guion", "conviértelo en diapositivas con la plantilla de la empresa", "¿qué dice esta presentación?", "cambia el precio en todas las diapositivas". For exporting a deck to PDF only, office-convert is enough.
---

# slides

Presentations with DeckCraft (headless, over MCP), ONLYOFFICE for checking, and minimal XML
edits for decks someone else made. Shared rules (language, configuration, first run, open
documents, routing, lessons): `${CLAUDE_PLUGIN_ROOT}/references/common.md` — read §1 and §4
before the first write in a session, §3 on first use.

| Script (quote the paths: they may contain spaces) | Use |
|---|---|
| `"${CLAUDE_SKILL_DIR}/scripts/check"` | status: DeckCraft, pandoc, uv, render engines, SVG renderer, template |
| `uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/md2deck.py" IN.md -o OUT.pptx [--template T] [--author NAME] [--preview P.png]` | a whole deck from a Markdown outline, in one pass |
| `uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/deck_preview.py" DECK P.png` | every slide in one image (rendered by ONLYOFFICE) |
| `uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/images.py" search\|fetch\|credits …` | openly licensed photos, with their credits |
| `uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/pptx_ops.py" dump\|edit …` | read a deck; change text in a received deck |
| `uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/pptx_fix.py" IN -o OUT [--check]` | make a DeckCraft deck clean for PowerPoint |
| `"${CLAUDE_PLUGIN_ROOT}/scripts/open_guard" FILE` | is a file open in another app? |
| `"${CLAUDE_PLUGIN_ROOT}/scripts/fidelity_check" ORIGINAL RESULT` | what an edit lost |
| `"${CLAUDE_PLUGIN_ROOT}/scripts/oo_render" IN OUT.pdf` | PDF export |
| `"${CLAUDE_PLUGIN_ROOT}/scripts/office-config" …` | settings (`OFFICE_TEMPLATE_PPTX`); not on the PATH |

Start with `check` (auto-approved). If `office-config setup-status slides` says `pending`, follow
common.md §3 (quick path when `STATUS ok`).

## Always

- **Never write over the user's file.** A new deck gets a name in the user's language next to
  its sources (`Office network renewal.pptx` for an English speaker); a changed deck becomes `<name> (edited).pptx` in the
  user's language. Run `open_guard` on the output name first (common.md §4).
- **Slide text is in the user's language** (or the language of the source the user wants
  presented). Short slides: a title that says the point, 3–6 bullets of a few words, one idea per
  slide; details, figures and the story go to the speaker notes.
- **Look before handing over:** `--preview` (or `deck_preview.py`) and read the image. Fix
  overflowing text, empty-looking slides and wrong pictures, then build again.
- Say what you made in the user's language: number of slides, the template or theme, which
  pictures came from where (licences), and anything left out.

## 1. A new deck (from a script, notes, a report or documents)

1. **Sources.** Read them: `docx_ops.py dump` (word skill) for .docx, `pdftotext -layout` for
   PDFs, `pptx_ops.py dump` for an old deck. Decide the storyline before writing slides.
2. **Template.** The user's corporate template if they mention one or `OFFICE_TEMPLATE_PPTX` is
   set (`.pptx` or `.potx`; its own sample slides are dropped unless `--keep-template-slides`).
   If they mention "our template" and none is configured, ask for the file once and offer
   `office-config set OFFICE_TEMPLATE_PPTX "<path>"`. No template: `--template none` (theme
   Slate; `--theme` Harbor, Ember, Meadow, Nocturne, Paper, Coral Reef or DeckCraft if the user
   wants other colours).
3. **Write the outline** as Markdown next to the output (`<name>.md`, kept so the user can edit
   and rebuild). If that name is already taken (typically the source itself: `notes.md` →
   `notes.pptx`), write it as `<name> (outline).md` instead and say so: a user's file is never
   overwritten, and the source stays byte-for-byte as it was. The syntax (pandoc's slide conventions; `md2deck.py --help` has every detail):

   ````markdown
   ---
   title: Office network renewal
   subtitle: Proposal for the board
   author: IT Department
   date: January 2026
   lang: en-GB           # proofing language and the credits slide's title
   transition: fade      # optional, every slide
   ---

   # Background          ← a section with its divider slide (only when the deck also uses ##)

   ## Why now            ← a slide; {layout="Two Content" transition=push .incremental}
   - Support ends in **June**
     - No more security patches
   ![Current rack](img/rack.jpg)    ← text + one visual = two-content slide, text left

   ::: notes
   What to say on this slide.
   :::

   ## The renewal costs 10,500 euros
   ```chart
   type: column          # bar, line, pie, doughnut, area, scatter, stackedColumn…
   title: Euros          # short: the slide title already says what it shows
   categories: [Hardware, Installation]
   series: {Euros: [8900, 1600]}   # one series: values on the bars, no legend, no value axis
   ```

   ## Fewer outages, lower bills
   ```diagram
   kind: stats           # big-number tiles: the figure, then what it means
   items:
     - "99.95 %": availability (was 99.2 %)
     - "−30 %": power use
     - "18 → 11": servers
   ```

   ## How we will do it
   ```diagram
   kind: process         # process | timeline | list | cycle | stats — drawn with editable shapes
   items: [Inventory, Purchase, Installation, Testing]
   ```
   ````

   Diagram blocks are YAML: an item `figure: caption` becomes a tile with a caption, so a
   caption that holds another colon goes in quotes (`- "18 → 11": "servers: after the merge"`).
   md2deck quotes such items itself and warns, rather than dropping the diagram, but the outline
   should carry the quotes.

   Tables are Markdown tables (first row = header); two columns are `:::: columns` with two
   `::: column` blocks. Leave a blank line before a heading, a picture or a block after a list:
   without it Markdown makes it part of the last item.

   **Design: a deck of bullet lists is the default to avoid.** Give most content slides one
   visual that carries the point, with at most 3–4 short bullets beside it (or none):
   key figures → `stats` tiles; amounts compared → a `chart`; steps or phases → `process` or
   `timeline`; risks/options/before–after → a table or `:::: columns`; a place or a thing → a
   photo. The slide title states the conclusion ("Hosting saves 500 euros a month"), not the
   topic ("Costs").
4. **Pictures.** The user's own files, or openly licensed photos (§3). SVG artwork from the user
   or made with the `inkscape` skill (media-skills plugin) goes in as is: `pptx_fix` adds the
   PNG copy PowerPoint needs.
5. **Build and look:**

   ```bash
   uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/md2deck.py" "deck.md" -o "Deck name.pptx" \
     --template "<template>" --preview "<scratch>/preview.png"
   ```

   Read `warnings` (missing template fonts, titles too long for the title box, text that may not
   fit, content left out) and the preview; fix the outline and rebuild until it looks right.
   Layout names in `{layout=…}` are the template's own (the error lists them).

   **Corporate templates made in-house** often have custom layout names (`Cover_Purple`,
   `TitleOnly`, `Title+3Columns`…) and no standard layout types. md2deck then picks a layout per
   role (cover, section divider, content, two content, title only) from the template's
   placeholders and names, and reports them in `layouts`; a role the template lacks (no
   title-and-content layout, say) falls back to the title-only layout with the text in a box over
   the content area. Check `layouts` against the preview and override a slide with `{layout=…}`
   when the choice is wrong. Also handled for these templates, and worth telling the user:
   - a fixed text shown on every layout, such as a classification label ("General",
     "Internal"), is filled on every slide (`labels_filled`) instead of being removed;
   - on a cover with separate boxes, `subtitle`, `author` and `date` go one per box;
   - fonts the master or layouts name that are not installed here are listed (a theme font that
     is installed under another name is not);
   - an entry with a wrong checksum in the template's zip is repaired in the working copy.
6. **Author.** Author and Last modified by are `--author`, the front matter's `author`, or the
   user's identity for the document's organisation (`office-config identity`: the directory name,
   never with an e-mail in it); without any they are blank, never the template's people
   (`template_author_cleared`). Keep personal names off the slides unless they ask.
7. **Finishing touches md2deck cannot express** (a shape, a colour, a picture style, an animation
   path): open the result with the DeckCraft MCP tools (`open_presentation`, `inspect_slide`,
   `run_command`, `render_slide`), save to the same output with `save_presentation`, then run
   `pptx_fix` on it. Only on decks this skill made: see §2 for decks from others.

## 2. A deck someone else made (Microsoft 365, a client, a colleague)

Never re-save it whole through DeckCraft: it drops transitions, SVG and some animations.

- **Read / summarise:** `pptx_ops.py dump FILE` (auto-approved): slide by slide, layout, title,
  text of every shape and table, pictures with alt text, notes, which slides have animations.
- **Change text** (a figure, a date, a name, a typo): write `[{"find": "2025", "replace": "2026"}]`
  (optional `"slides": [3, 4]`, `"notes": false`, `"where": "all"` for layouts and masters: a
  footer or logo text seen on every slide usually lives on the master, so "everywhere" needs it) and run
  `pptx_ops.py edit FILE edits.json -o "<name> (edited).pptx"`. `not_found` / `in_field_or_split`
  problems: check the exact text with `dump` (a slide number or date field is not editable text);
  `already_replaced` only means an earlier edit in the list took that text.
  Then `fidelity_check FILE RESULT --text-changed` (the edits are intended: without the flag the
  changed words count as lost text) and `dump` the result to confirm.
- **Add or rebuild slides in it:** ONLYOFFICE Document Builder (office-convert §5) or the built-in
  `pptx` skill (python-pptx on the file), then `fidelity_check`. Or build the new slides with
  md2deck using the deck itself as `--template` and give them to the user as a separate file to
  paste in (Reuse Slides), saying so.

## 3. Openly licensed pictures

Searching sends the query to Openverse and Wikimedia Commons (no account); downloading needs the
user's OK each time.

1. `images.py search "data centre rack" -n 8 --save "<scratch>/img-search.json"`: only licences
   that allow commercial use and changes (CC0, public domain, CC BY, CC BY-SA); English queries
   find more.
2. Show the user the candidates (title, author, licence, size, page) — or render a few
   thumbnails — and ask which to use; confirm the download (file count and folder).
3. `images.py fetch "<scratch>/img-search.json" --pick 2,5 --to "<deck folder>/img"`: real images
   only, credits recorded in `img/credits.json`.
4. md2deck adds each picture's credit to its slide's notes and a credits slide at the end
   (`--no-credits-slide` if the user credits elsewhere; CC BY and BY-SA require credit somewhere).
   The credits slide is not counted in a slide count the user asked for ("5 or 6 slides"): say
   it is extra; do not merge content slides to make room for it.

## 4. Animations, artwork and video

In this order: DeckCraft's own (transitions with `transition:`, list builds with
`.incremental`; anything else through `run_command`: `animation.add`, `animation.timing`,
motion paths, `transition.set` with morph) → ONLYOFFICE Document Builder → the media-skills
plugin: `inkscape` for illustrations and logos (SVG), `blender` / `kdenlive` for a short video
inserted with `insert.video` (H.264 MP4). If media-skills is not installed, say so and skip.

## 5. Checks before handing over

- md2deck runs `pptx_fix` itself; after any MCP editing run it again (`--check` tells whether
  anything is pending). It adds PNG copies of SVG pictures, the workbook charts need for
  "Edit Data", and removes the placeholder title "Chart Title".
- Schema validation when `check` (word skill) lists `docx_validator`: it validates .pptx too
  (`uv run --with defusedxml --with lxml python3 "<docx_validator>" DECK.pptx`, run from two
  folders above it). On slides, layouts and masters it reports only the defects PowerPoint
  refuses or "repairs" (a colour that is not six hex digits, a NaN position or size, an unknown
  dash style, an empty text body…), not every schema error: "All validations PASSED!" means
  PowerPoint will open the deck, not that its XML is schema-perfect.
- A PDF: `oo_render DECK.pptx DECK.pdf`; handouts or notes pages: DeckCraft `export` with
  `layout: handouts|notes`.
- DeckCraft's SmartArt (`insert.smartArt`) is not used: ONLYOFFICE cannot open it. Diagrams are
  shapes.
