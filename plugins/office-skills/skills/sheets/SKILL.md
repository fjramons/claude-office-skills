---
name: sheets
description: Make and change Excel workbooks (.xlsx, .xlsm) with the local tools — new spreadsheets with real formulas, tables, number formats, charts, conditional formatting and drop-down lists, built with GridCraft and with every result calculated and checked for errors; minimal, safe edits to workbooks received from Microsoft 365 (a value, a formula, a text everywhere) that keep pivot tables, macros, charts and defined names intact, then recalculate; and tables pulled out of PDFs, Word documents, web pages or CSV files into Excel with the numbers as real numbers (1.234,56 or 1,234.56). Use it whenever the user wants a spreadsheet, an Excel, a budget, a tracker, a table with totals or a chart, wants a received .xlsx read, explained, corrected or updated, wants formulas checked or recalculated, or wants the tables of a document in Excel — even without saying "Excel", e.g. "make me a budget with monthly totals and a chart", "change the price in B7 and recalculate", "why does this sheet show #REF!?", "put the tables of this PDF in a spreadsheet", "hazme una hoja de cálculo con los gastos del trimestre", "cambia el IVA al 21 % en este Excel", "pásame las tablas de este PDF a Excel", "¿qué fórmulas fallan en este libro?". For only converting a sheet (to PDF, CSV, ODS) office-convert is enough.
---

# sheets

Workbooks with GridCraft (headless, over MCP) and minimal XML edits for workbooks someone else
made. Shared rules (language, configuration, first run, open documents, routing, lessons):
`${CLAUDE_PLUGIN_ROOT}/references/common.md` — read §1 and §4 before the first write in a
session, §3 on first use.

| Script (quote the paths: they may contain spaces) | Use |
|---|---|
| `"${CLAUDE_SKILL_DIR}/scripts/check"` | status: GridCraft, uv, render engines |
| `uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/xlsx_build.py" SPEC.yaml -o OUT.xlsx --preview P.png` | a whole new workbook from a spec, results calculated and checked, plus a picture of it |
| `uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/xlsx_ops.py" dump FILE [--json] [--sheet S] [--rows N]` | read a workbook: sheets, names, tables, formulas and their results |
| `uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/xlsx_ops.py" set FILE EDITS.json -o OUT` | change values, formulas or text in a received workbook, then recalculate |
| `uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/xlsx_ops.py" recalc FILE -o OUT` / `check FILE` | recalculate every formula / list formula errors without writing |
| `uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/xlsx_ops.py" preview FILE P.png [--pages N]` | a picture of any workbook (every visible sheet, as printed) |
| `uv run -q --script "${CLAUDE_SKILL_DIR}/scripts/tables_extract.py" IN --list` / `-o SPEC.json` | the tables of a PDF, .docx, web page or CSV, as a spec for `xlsx_build` |
| `"${CLAUDE_PLUGIN_ROOT}/scripts/open_guard" FILE` | is a file open in another app? |
| `"${CLAUDE_PLUGIN_ROOT}/scripts/fidelity_check" ORIGINAL RESULT` | what an edit lost |
| `"${CLAUDE_PLUGIN_ROOT}/scripts/oo_render" IN OUT.pdf` | PDF export (every visible sheet) |

Start with `check` (auto-approved). If `office-config setup-status sheets` says `pending`, follow
common.md §3 (quick path when `STATUS ok`). Every script ends with a `RESULT_OK {json}` or
`RESULT_ERROR {json}` line: read it, and tell the user what it means in their language.

## Always

- **Never write over the user's file.** A new workbook gets a name in the user's language next to
  its sources (`Presupuesto 2026.xlsx` for a Spanish speaker); a changed one becomes
  `<name> (edited).xlsx` in the user's language (`(editado)` in Spanish). Run `open_guard` on
  the output name first (common.md §4): Excel and ONLYOFFICE lock open workbooks.
- **Calculations are formulas, not typed results.** A total is `=SUM(D2:D13)`, a VAT amount is
  `=D2*VAT`: the user changes an input and everything follows. Assumptions (rates, prices,
  targets) go in their own cells, ideally on a `Settings`/`Supuestos` sheet with a defined name,
  never buried as constants inside formulas.
- **Formulas are written as Excel stores them:** English function names, commas between
  arguments, dots for decimals (`=ROUND(B2*1.21,2)`, `=IF(C2>0,"yes","no")`) — whatever language
  the user's Excel shows. Text the user sees (headers, sheet names, labels) is in their language.
- **No formula errors handed over.** `xlsx_build` and `xlsx_ops set/recalc` report
  `formula_errors`; fix each one (or explain it if it is intended, like `#N/A` for "not found").
- **Look before handing over** a new or visibly changed workbook: `--preview P.png` on
  `xlsx_build`, or `xlsx_ops.py preview`, with P.png in a temporary folder (your scratchpad), not
  the user's; read the image. Fix `####` columns, wrong number formats, charts that plot the wrong
  thing. Both clean up their own temporary files: leave nothing else behind in the user's folder
  or the work folder.
- Say what you made in the user's language: sheets, what the formulas calculate, the totals or key
  results (read them from the RESULT line or `dump`), charts, and anything left out.

## 1. A new workbook

1. **Design it first.** One table per sheet, headers in row 1, starting at A1, one row per record,
   no blank rows or merged cells inside the data (they break sorting, filters and pivot tables).
   Totals in a last row (`total_row: true`) or on a summary sheet. Inputs and assumptions on their
   own sheet with defined names. One chart per question the user wants answered.
2. **Write the spec** next to the output as `<name>.yaml` (kept, so the user can change and
   rebuild). `xlsx_build.py --help` has every key; the common ones:

   ```yaml
   names: {VAT: "=Settings!$B$1"}
   sheets:
     - name: Sales
       rows:
         - [Month, Units, Price, Revenue, With VAT]
         - [2026-01-31, 120, 9.5, "=B2*C2", "=D2*(1+VAT)"]
         - [2026-02-28, 95, 9.5, "=B3*C3", "=D3*(1+VAT)"]
         - [Total, "=SUM(B2:B3)", null, "=SUM(D2:D3)", "=SUM(E2:E3)"]
       total_row: true
       table: {name: Sales}
       columns:
         A: {format: "mmm yyyy"}
         "C:E": {format: "#,##0.00 €", width: 14}
       freeze: true
       conditional: [{range: "D2:D3", rule: {type: dataBar, color: "#5B9BD5"}}]
       validation: [{range: "B2:B3", type: whole, operator: greaterOrEqual, formula1: "0"}]
       charts: [{range: "A1:B3", type: column, title: Units by month, at: G2, options: {dataLabels: true}}]
       page: {orientation: landscape}
     - name: Settings
       rows: [[VAT, 0.21]]
       header: false
       columns: {B: {format: "0%"}}
   ```

   - Quote text that contains a comma or a colon (`"Cloud, AWS"`): in a YAML `[...]` list an
     unquoted comma splits the cell in two (`xlsx_build` warns in `notes`).
   - Dates as ISO text (`2026-01-31`) become real dates; give the column a `format`.
   - A chart's `range` starts with the label column (text or dates) followed by the value
     columns; a date label column becomes the category axis. Column, bar and area charts start
     at zero and the value axis uses the plotted column's number format; `axis: {min, max,
     format}` on a chart changes that. One series gets no legend (the title names it).
   - Every sheet prints one page wide (`page: {fit_width: false}` to stop it).
   - Number formats are format codes: `#,##0`, `#,##0.00`, `0.0%`, `#,##0.00 €`,
     `[$$-409]#,##0.00`, `dd/mm/yyyy`. The viewer's locale shows the separators (1.234,56 in
     Spanish Excel); the code always uses `,` for thousands and `.` for decimals.
   - Anything else GridCraft can do goes in `commands` (`list_commands` on the GridCraft MCP
     server finds the id and its parameters).
3. **Build**, read the RESULT (`formula_errors` must be empty), look at the render, fix the spec
   and rebuild into a new name if needed (`xlsx_build` never overwrites).
4. For a touch afterwards (one more format, a cell comment), open the result with the GridCraft
   MCP tools (`open_workbook`, `format_range`, `execute_command`, `save_workbook` to a new name)
   — fine for workbooks GridCraft made itself.

## 2. A workbook someone else made (Microsoft 365, a client, a colleague)

GridCraft re-saves are not faithful enough for others' files yet (a defined name and some
features can be lost: `docs/compat-matrix.md`), so changes are minimal XML edits: every part you
did not change (pivot tables, macros, charts, slicers, styles, external links) is copied byte for
byte.

- **Read / explain / audit:** `xlsx_ops.py dump FILE` (auto-approved): sheets (hidden ones
  marked), used range, tables, merges, validations, conditional formats, charts, pivot tables,
  defined names, and each cell with its formula and cached result. Long sheets are cut at 40
  rows: `--rows N`, `--sheet NAME` or `--json` for all. For analysis beyond reading (group,
  filter, compare), load the `--json` dump or the file itself in a short `uv run --with pandas`
  script; do not change the workbook to answer a question.
- **Formula errors** ("why does it show #REF!?"): `xlsx_ops.py check FILE` recalculates in
  memory and lists each error with its formula; `dump` shows the cells it refers to. Explain the
  cause (a deleted sheet or row, a name pointing at `#REF!`, a division by an empty cell) and
  offer the fix.
- **Change values, formulas or text:** write `EDITS.json` and run `set`:

  ```json
  [{"sheet": "Data", "cell": "B7", "value": 12500},
   {"sheet": "Data", "cell": "D9", "formula": "=SUM(D2:D8)"},
   {"sheet": "Settings", "cell": "B1", "value": 0.21},
   {"find": "2025", "replace": "2026"}]
  ```

  `value` is a number, text, `true`/`false` or `null` (clears the cell); the cell keeps its
  style. `find` changes text cells only (never formulas), optionally on one `sheet`. After the
  edits GridCraft recalculates every formula on a copy and the new results are stored in the
  file (`results_changed` lists them: tell the user the totals that moved). Excel is also told to
  recalculate when it opens the file.
- A cell holding a **shared formula** for a block (Excel's fill-down) is refused: change the cells
  one by one with `formula` edits.
- **Structural changes** (insert or delete rows/columns, a new sheet, sort, a new chart in a
  received file): do them in GridCraft on a copy (`open_workbook`, commands, `save_workbook` to a
  new name), then `fidelity_check ORIGINAL RESULT` and tell the user exactly what it reports as
  lost; if something important is lost, offer ONLYOFFICE Document Builder (office-convert §5) or
  the built-in `xlsx` skill instead.
- **Never** touch VBA macros (`.xlsm` keeps them as they are), never "refresh" a pivot table
  (Excel refreshes it on open or with Refresh All: say so), never remove a sheet's protection.
- `.xls`, `.ods` or `.numbers`: convert to .xlsx first with office-convert, and say so.

## 3. Tables from a PDF, Word document, web page or CSV

1. `tables_extract.py IN --list` (auto-approved) shows the tables found, with their size and
   first row. For long PDFs pass `--pages 3-7`.
2. **Copy, do not recompute.** The user wants the document's tables in Excel: every cell keeps
   the figure the document shows (a total, a percentage, a variation), as a number. Do not
   replace them by formulas or recalculate them unless the user asks; if a total does not add
   up, say so instead of correcting it. Formulas the user asked for (a new total, a chart) go in
   new columns or rows.
3. `tables_extract.py IN -o <name>.json [--pages …]` writes a spec: one sheet per table,
   numbers as numbers with a format per column, dates as dates, codes such as `00123` kept as
   text. The decimal separator is decided per table from the cells; `--decimal comma|dot`
   overrides it when a table only has ambiguous values like `1.234`.
4. **Review the spec before building:** rename sheets to something meaningful in the user's
   language, check headers (a table split across pages comes out as two: join their `rows`),
   drop repeated header rows, add totals or charts if the user wants them. The RESULT line tells
   which columns became numbers: a column you expected as numbers but missing there needs a look.
5. `xlsx_build.py <name>.json -o <name>.xlsx --preview P.png`, then check a few figures against
   the source. Keep `<name>.json` next to the workbook only if the user may want to rebuild it.

A scanned PDF has no text to extract ("no tables found"): it needs OCR first (pdf skill or the
built-in `pdf` skill).

## 4. Checks before handing over

- RESULT_OK, with `formula_errors` empty (or each one explained).
- New and restructured workbooks: render and look (see Always).
- Received workbooks after `set`: the RESULT shows only the edits you meant and the results you
  expected to change; after a GridCraft step, `fidelity_check` is clean or its losses are told.
- The reply says where the file is, what changed, the key figures, and anything the user has to
  do in Excel (refresh pivot tables, enable macros).

## Lessons (from use)

- GridCraft writes charts with the grey monochrome style and charts a date column as one more
  series; `xlsx_build` fixes both after saving (theme colours; dates as the category axis).
- GridCraft returns integral results as floats (25.0); `xlsx_ops` stores them as integers.
- GridCraft has no command for a chart's axis scale or format: `xlsx_build` sets them in the
  saved file (`axis`), so there is no need to edit chart XML by hand.
- ONLYOFFICE x2t exports only the active sheet of a workbook unless told otherwise; `oo_render`
  asks it for every visible sheet.
