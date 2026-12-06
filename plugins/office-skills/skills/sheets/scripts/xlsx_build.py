# /// script
# requires-python = ">=3.10"
# dependencies = ["lxml>=5,<7", "pyyaml>=6", "pillow>=10"]
# ///
"""xlsx_build - build a new workbook from a JSON/YAML spec with GridCraft (headless), save it as
.xlsx with every formula's result already calculated, and check it for formula errors.

  xlsx_build.py SPEC.(json|yaml) -o OUT.xlsx [--preview P.png]

Spec (only `sheets` and each sheet's `name` are required):

  names: {VAT: "=Settings!$B$2"}                 # defined names, workbook scope
  sheets:
    - name: Sales
      at: A1                                     # top-left cell of `rows` (default A1)
      rows:                                      # first row = headers; "=..." = formula
        - [Month, Units, Price, Revenue]         #   (English function names, commas)
        - [2026-01-31, 120, 9.5, "=B2*C2"]      # ISO dates become real dates
      total_row: true                            # last row is a totals row: bold, outside the table
      table: true                                # or {name: Sales, style: TableStyleMedium2}
      columns:                                   # by letter or range of letters
        A: {format: "mmm yyyy"}
        "C:D": {format: "#,##0.00 \\u20ac", width: 14}   # width in characters
      freeze: A2                                 # true = below the header row
      format: [{range: "A1:D1", bold: true, fillColor: "#DDEBF7"}]   # format_range arguments
      conditional: [{range: "D2:D13", rule: {type: dataBar, color: "#5B9BD5"}}]
      validation: [{range: "B2:B13", type: whole, operator: greaterOrEqual, formula1: "0"}]
      charts: [{range: "A1:B13", type: column, title: "Units by month", at: F2,
                options: {legend: none, dataLabels: true},           # chart.set arguments
                axis: {min: 0, format: "#,##0"}}]                    # value axis (default: bars from 0,
                                                                     #   the format of the plotted column)
      print_titles: "1:1"
      page: {orientation: landscape, paper: A4}   # every sheet prints one page wide (fit_width: false to stop it)
  commands: [{command: view.zoom, params: {zoom: 120}, sheet: Sales}]   # any GridCraft command

Column widths not given are autofitted. Without `table`, the header row is bold with a bottom border.
Last line: RESULT_OK {json} or RESULT_ERROR {json}.
"""
import argparse
import datetime as dt
import json
import os
import re
import shutil
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
PLUGIN = HERE.parents[2]
sys.path.insert(0, str(PLUGIN / "scripts" / "lib"))
sys.path.insert(0, str(HERE))
sys.dont_write_bytecode = True

from xlsx_ops import Book, col_letters, col_num, split_ref, s as S  # noqa: E402

DATE_RX = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def done(ok, **kw):
    print(("RESULT_OK " if ok else "RESULT_ERROR ") + json.dumps(kw, ensure_ascii=False, default=str))
    sys.exit(0 if ok else 1)


def load_spec(path):
    text = Path(path).read_text(encoding="utf-8")
    if Path(path).suffix.lower() in (".yaml", ".yml"):
        import yaml
        return yaml.safe_load(text)
    return json.loads(text)


def excel_serial(d):
    return (d - dt.date(1899, 12, 30)).days


def cell_value(v, date_cols, j):
    """A spec value as GridCraft should store it (ISO dates -> serial numbers)."""
    if isinstance(v, dt.datetime):
        v = v.date()
    if isinstance(v, dt.date):
        date_cols.add(j)
        return excel_serial(v)
    if isinstance(v, str) and DATE_RX.match(v):
        try:
            d = dt.date.fromisoformat(v)
            date_cols.add(j)
            return excel_serial(d)
        except ValueError:
            return v
    return v


def col_span(key):
    a, _, b = str(key).upper().partition(":")
    return a, b or a


def build(spec, g, stage, dates, charts):
    """Run the spec in GridCraft. `dates` gets {(sheet, column letter): number format} of date columns;
    `charts` gets, in insertion order, what fix_charts needs for each chart (title, type, axis)."""
    log = []
    sheets = spec.get("sheets") or []
    if not sheets:
        raise ValueError("the spec has no sheets")
    names = [sh["name"] for sh in sheets]
    if len(set(names)) != len(names):
        raise ValueError("two sheets have the same name")
    # sheets, in order: the new workbook has one sheet, which becomes the first
    g.cmd("sheet.rename", sheet=0, name=names[0])
    for i, n in enumerate(names[1:], start=1):
        g.cmd("home.insertSheet", name=n, before=i)
    info = g.tool("inspect_workbook") or {}
    order = [x.get("name") for x in info.get("sheets", [])] if isinstance(info, dict) else []
    if order and order != names:
        log.append(f"sheet order is {order}")

    for sh in sheets:
        name = sh["name"]
        g.cmd("sheet.activate", sheet=name)
        rows = sh.get("rows") or []
        at = (sh.get("at") or "A1").upper()
        c0, r0 = col_num(split_ref(at)[0]), split_ref(at)[1]
        width = max((len(r) for r in rows), default=0)
        if rows and sh.get("header", True):
            for k, r in enumerate(rows[1:], start=2):
                if len(r) > len(rows[0]):   # often an unquoted comma in a YAML flow list: "[Cloud, AWS, 3150]"
                    log.append(f"{name}: row {k} has {len(r)} cells, the header {len(rows[0])}; "
                               "quote text that contains a comma")
        date_cols = set()
        values = [[cell_value(v, date_cols, j) for j, v in enumerate(r)] + [None] * (width - len(r)) for r in rows]
        last_row = r0 + len(rows) - 1
        last_col = col_letters(c0 + width - 1) if width else col_letters(c0)
        if rows:
            g.tool("write_range", range=f"'{name}'!{at}", values=values, parse=False)
        used = f"{at}:{last_col}{last_row}" if rows else at
        data_first = r0 + 1

        # dates got serial numbers: give their columns a date format unless one is set
        cols_spec = {k.upper() if isinstance(k, str) else col_letters(k): v for k, v in (sh.get("columns") or {}).items()}
        for j in sorted(date_cols):
            letter = col_letters(c0 + j)
            if not any(col_num(col_span(k)[0]) <= c0 + j <= col_num(col_span(k)[1]) and "format" in v
                       for k, v in cols_spec.items()):
                cols_spec.setdefault(letter, {})["format"] = "yyyy-mm-dd"
        for j in date_cols:
            fmt = next((v["format"] for k, v in cols_spec.items()
                        if col_num(col_span(k)[0]) <= c0 + j <= col_num(col_span(k)[1]) and "format" in v), "yyyy-mm-dd")
            dates[(name, col_letters(c0 + j))] = fmt

        total = bool(sh.get("total_row")) and len(rows) > 2
        table = sh.get("table")
        if table and rows:
            t = table if isinstance(table, dict) else {}
            body = f"{at}:{last_col}{last_row - 1}" if total else used
            args = {"range": f"'{name}'!{body}", "style": t.get("style", "TableStyleMedium2")}
            if t.get("name"):
                args["name"] = t["name"]
            g.tool("create_table", **args)
        elif rows and sh.get("header", True):
            g.tool("format_range", range=f"'{name}'!{at}:{last_col}{r0}", bold=True, borders="bottom")
        if total:
            g.tool("format_range", range=f"'{name}'!{col_letters(c0)}{last_row}:{last_col}{last_row}", bold=True,
                   borders="topDoubleBottom")

        autofit = []
        for key, cs in cols_spec.items():
            a, b = col_span(key)
            if cs.get("format") and last_row >= data_first:
                g.tool("format_range", range=f"'{name}'!{a}{data_first}:{b}{last_row}", numberFormat=cs["format"])
            if cs.get("width"):
                g.cmd("home.columnWidth", cols=f"{a}:{b}", chars=cs["width"])
        for j in range(width):
            letter = col_letters(c0 + j)
            if not any(col_num(col_span(k)[0]) <= c0 + j <= col_num(col_span(k)[1]) and cs.get("width")
                       for k, cs in cols_spec.items()):
                autofit.append(f"{letter}:{letter}")
        if autofit:
            g.cmd("home.autofitColumnWidth", cols=",".join(autofit))

        for f in sh.get("format") or []:
            f = dict(f)
            rng = f.pop("range")
            g.tool("format_range", range=rng if "!" in rng else f"'{name}'!{rng}", **f)
        for cf in sh.get("conditional") or []:
            g.cmd("home.conditionalFormat", **cf)
        for v in sh.get("validation") or []:
            g.cmd("data.validation", **v)
        freeze = sh.get("freeze")
        if freeze:
            g.cmd("view.freezePanes", cell=f"{col_letters(c0)}{r0 + 1}" if freeze is True else str(freeze).upper())
        if sh.get("print_titles"):
            g.cmd("pageLayout.printTitles", rows=sh["print_titles"])
        for ch in sh.get("charts") or []:
            args = {k: v for k, v in ch.items() if k in ("range", "type", "title", "at", "subtype")}
            g.tool("insert_chart", **args)   # the new chart is selected: the commands below act on it
            first_area = str(ch.get("range", "")).split(",")[0].replace("$", "").split("!")[-1]
            a_col, _, b_col = first_area.partition(":")
            vcol = re.sub(r"\d", "", b_col or a_col).upper()
            vfmt = next((v["format"] for k, v in cols_spec.items()
                         if vcol and col_num(col_span(k)[0]) <= col_num(vcol) <= col_num(col_span(k)[1]) and "format" in v), None)
            charts.append({"title": ch.get("title"), "type": ch.get("type", "column"),
                           "axis": dict(ch.get("axis") or {}), "value_format": vfmt,
                           "legend_set": "legend" in (ch.get("options") or {})})
            g.cmd("chart.changeColors", palette=ch.get("palette", "colorful"))
            if ch.get("options"):
                g.cmd("chart.set", **ch["options"])
        page = sh.get("page") or {}
        if page.get("orientation") or page.get("paper"):
            g.cmd("pageLayout.pageSetup", **{k: page[k] for k in ("orientation", "paper") if page.get(k)})
        if page.get("fit_width", True):   # a sheet split across pages is never wanted
            g.cmd("pageLayout.scaleToFit", width=1, height=0)

    for n, ref in (spec.get("names") or {}).items():
        g.cmd("formulas.defineName", name=n, refersTo=ref if str(ref).startswith("=") else "=" + str(ref))
    for c in spec.get("commands") or []:
        if c.get("sheet"):
            g.cmd("sheet.activate", sheet=c["sheet"])
        g.cmd(c["command"], **(c.get("params") or {}))
    g.cmd("sheet.activate", sheet=names[0])
    g.tool("select", range="A1")
    return log


C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
REF_RX = re.compile(r"^'?(.+?)'?!\$?([A-Z]+)\$?\d+")


def set_axis(root, q, axis, kind, value_format):
    """Value axis scale and number format (GridCraft has no command for either)."""
    from lxml import etree
    vals = [float(v.text) for v in root.iter(q("v")) if v.getparent().tag == q("pt") and
            v.getparent().getparent().tag == q("numCache") and v.getparent().getparent().getparent().getparent().tag == q("val")
            and re.match(r"^-?[\d.]+(E[-+]?\d+)?$", v.text or "")]
    lo = axis.get("min")
    if lo is None and kind in ("column", "bar", "area") and vals and min(vals) >= 0:
        lo = 0   # bars that do not start at zero exaggerate differences
    fmt = axis.get("format") or value_format
    changed = False
    for ax in root.iter(q("valAx")):
        sc = ax.find(q("scaling"))
        for key, val in (("max", axis.get("max")), ("min", lo)):
            if val is None or sc is None:
                continue
            el = sc.find(q(key))
            if el is None:
                el = etree.SubElement(sc, q(key))   # schema order: logBase, orientation, max, min
                if key == "max" and sc.find(q("min")) is not None:
                    sc.find(q("min")).addprevious(el)
            el.set("val", repr(float(val)))
            changed = True
        nf = ax.find(q("numFmt"))
        if fmt and nf is not None:
            nf.set("formatCode", fmt)
            nf.set("sourceLinked", "0")
            changed = True
    return changed


def fix_charts(path, dates, charts=()):
    """Charts as Excel users expect them: theme colours, not greys; a date column as the category
    axis (GridCraft charts it as a series of numbers); bars from zero and the value axis in the
    data's number format, or the spec's `axis: {min, max, format}`."""
    import zipfile
    from lxml import etree
    q = lambda t: f"{{{C}}}{t}"  # noqa: E731
    fixed = 0
    with zipfile.ZipFile(path) as z:
        parts = {}
        chart_parts = sorted((n for n in z.namelist() if re.match(r"^xl/charts/chart\d+\.xml$", n)),
                             key=lambda n: int(re.sub(r"\D", "", n.rsplit("/", 1)[1])))
        pending = list(charts)
        for i, n in enumerate(chart_parts):
            root = etree.fromstring(z.read(n))
            touched = False
            title = "".join(t.text or "" for t in root.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}t")
                            if any(a.tag == q("title") for a in t.iterancestors()))
            spec = next((c for c in pending if c.get("title") and c["title"] == title), None) or \
                (pending[0] if pending and len(chart_parts) - i == len(pending) else None)
            if spec in pending:
                pending.remove(spec)
            st = root.find(q("style"))
            if st is not None and st.get("val") == "1" and root.find(f".//{q('ser')}/{q('spPr')}") is None:
                st.set("val", "2")   # style 1 is drawn in greys by Excel and ONLYOFFICE; 2 uses the theme colours
                touched = True
            for kind in ("barChart", "lineChart", "areaChart"):
                for ch in root.iter(q(kind)):
                    sers = ch.findall(q("ser"))
                    if len(sers) < 2 or any(x.find(q("cat")) is not None for x in sers):
                        continue
                    f = sers[0].find(f"{q('val')}/{q('numRef')}/{q('f')}")
                    m = REF_RX.match(f.text) if f is not None and f.text else None
                    fmt = dates.get((m.group(1), m.group(2))) if m else None
                    if not fmt:
                        continue
                    val = sers[0].find(q("val"))
                    fc = val.find(f".//{q('formatCode')}")
                    if fc is not None:
                        fc.text = fmt
                    for x in sers[1:]:
                        cat = etree.Element(q("cat"))
                        cat.append(etree.fromstring(etree.tostring(val.find(q("numRef")))))
                        x.find(q("val")).addprevious(cat)
                    ch.remove(sers[0])
                    for i, x in enumerate(sers[1:]):
                        x.find(q("idx")).set("val", str(i))
                        x.find(q("order")).set("val", str(i))
                    for ax in root.iter(q("catAx")):
                        nf = ax.find(q("numFmt"))
                        if nf is not None:
                            nf.set("formatCode", fmt)
                            nf.set("sourceLinked", "0")
                    if len(sers) == 2:   # one series left: its name is the title's job, not a legend's
                        for lg in root.iter(q("legend")):
                            lg.getparent().remove(lg)
                    touched = True
            if spec and not spec.get("legend_set") and spec["type"] not in ("pie", "doughnut") \
                    and len(list(root.iter(q("ser")))) == 1:
                for lg in list(root.iter(q("legend"))):   # one series: the title names it
                    lg.getparent().remove(lg)
                    touched = True
            if spec and spec["type"] not in ("pie", "doughnut", "scatter", "bubble", "radar") \
                    and set_axis(root, q, spec["axis"], spec["type"], spec["value_format"]):
                touched = True
            if touched:
                parts[n] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                fixed += 1
        if not parts:
            return 0
        tmp = Path(str(path) + ".charts")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
            for it in z.infolist():
                zo.writestr(it.filename, parts.get(it.filename) or z.read(it.filename))
    tmp.replace(path)
    return fixed


def verify(path):
    """Formula errors and formulas with no stored result in the saved file."""
    b = Book(path)
    errors, empty, formulas = [], [], 0
    for name, part, _ in b.sheets:
        for c in b.tree(part).iter(S("c")):
            if c.find(S("f")) is None:
                continue
            formulas += 1
            kind, val, f = b.cell_value(c)
            if kind == "error":
                errors.append({"cell": f"{name}!{c.get('r')}", "error": val, "formula": f})
            elif kind == "empty":
                empty.append(f"{name}!{c.get('r')}")
    return formulas, errors, empty


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("spec")
    ap.add_argument("-o", "--output", required=True)
    ap.add_argument("--preview", metavar="P.png", help="also render the workbook (ONLYOFFICE) to one image to look at")
    a = ap.parse_args()
    out = Path(a.output)
    if out.suffix.lower() not in (".xlsx", ".xlsm"):
        done(False, error="OUT must end in .xlsx")
    if out.exists():
        done(False, error="OUT exists; choose a new name", output=str(out))
    try:
        spec = load_spec(a.spec)
    except Exception as e:
        done(False, error=f"cannot read the spec: {e}")

    from mcpclient import App
    import officeconfig as oc
    work = Path(os.path.expanduser(oc.get("OFFICE_WORK_DIR", "~/.local/share/claude-office-skills/work")))
    work.mkdir(parents=True, exist_ok=True)
    stage = Path(tempfile.mkdtemp(prefix="xlsx-build-", dir=work))
    try:
        with App("gridcraft", stage, client="xlsx_build") as g:
            dates, charts = {}, []
            log = build(spec, g, stage, dates, charts)
            g.tool("save_workbook", path=str(stage / "book.xlsx"))
        out.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(stage / "book.xlsx", out)
        fix_charts(out, dates, charts)
    except FileNotFoundError as e:
        done(False, error=str(e), hint="GridCraft is needed to build workbooks (see office-config check)")
    except (RuntimeError, KeyError, ValueError, TypeError) as e:
        done(False, error=str(e).strip('"'))
    finally:
        shutil.rmtree(stage, ignore_errors=True)
    formulas, errors, empty = verify(out)
    extra = {}
    if a.preview:
        from xlsx_ops import preview
        try:
            extra["preview"] = preview(out, Path(a.preview))
        except Exception as e:   # the workbook is fine; only the picture is missing
            extra["preview_error"] = str(e)
    done(not errors, output=str(out), sheets=[sh["name"] for sh in spec["sheets"]], formulas=formulas,
         formula_errors=errors[:100], formulas_without_result=empty[:50], notes=log, **extra)


if __name__ == "__main__":
    main()
