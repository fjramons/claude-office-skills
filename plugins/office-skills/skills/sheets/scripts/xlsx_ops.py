# /// script
# requires-python = ">=3.10"
# dependencies = ["lxml>=5,<7", "pillow>=10"]
# ///
"""xlsx_ops - read a workbook and change it with minimal XML edits (every other part is copied
byte for byte: pivot tables, charts, macros, slicers, external links, styles stay as they were),
then recalculate the formulas with GridCraft on a copy and store the new results in the file.

  dump FILE [--json] [--sheet NAME] [--rows N]
        Sheets (state, used range, tables, merges, validations, conditional formats, charts,
        pivots, comments), defined names, and the cells: value, or formula and its cached result.
  set FILE EDITS.json -o OUT [--no-recalc]
        EDITS.json is a list of
          {"sheet": "Data", "cell": "B7", "value": 12500}        number, text, true/false, null (clear)
          {"sheet": "Data", "cell": "D9", "formula": "=SUM(D2:D8)"}
          {"find": "2025", "replace": "2026"}                    text cells; optional "sheet"
        Formulas are written in Excel's file language: English function names, commas between
        arguments, dots for decimals ("=ROUND(B2*1.21,2)"), whatever the user's Excel shows.
        The style of an edited cell is kept. Then the formulas are recalculated (see recalc).
  recalc FILE -o OUT
        Formula results recalculated by GridCraft and stored as each formula's cached value
        (what viewers and libraries read); Excel is also told to recalculate on open.
  preview FILE P.png [--pages N]
        Render the workbook with ONLYOFFICE (or LibreOffice) and stack its first pages (default 3)
        into one image to look at. Temporary files are removed.
  check FILE
        Recalculate in memory and report formula errors (#REF!, #DIV/0!, #NAME?, #VALUE!…) and
        results that differ from the cached ones. Writes nothing.

OUT must be a new file. Last line: RESULT_OK {json} or RESULT_ERROR {json}.
"""
import argparse
import copy
import json
import posixpath
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

from lxml import etree

HERE = Path(__file__).resolve().parent
PLUGIN = HERE.parents[2]
sys.path.insert(0, str(PLUGIN / "scripts" / "lib"))
sys.dont_write_bytecode = True

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
ERRORS = ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!", "#CALC!")
CELL_RX = re.compile(r"^([A-Z]{1,3})(\d+)$")


def s(t):
    return f"{{{S}}}{t}"


def done(ok, **kw):
    print(("RESULT_OK " if ok else "RESULT_ERROR ") + json.dumps(kw, ensure_ascii=False, default=str))
    sys.exit(0 if ok else 1)


def col_num(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def col_letters(n):
    out = ""
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def split_ref(ref):
    m = CELL_RX.match(ref.upper().replace("$", ""))
    if not m:
        raise ValueError(f"not a cell reference: {ref}")
    return m.group(1), int(m.group(2))


def rels_of(z, part):
    d, b = posixpath.split(part)
    rn = posixpath.join(d, "_rels", b + ".rels")
    if rn not in z.namelist():
        return {}
    def target(t):
        return t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(d, t))
    return {r.get("Id"): (r.get("Type").rsplit("/", 1)[-1], target(r.get("Target")))
            for r in etree.fromstring(z.read(rn)) if r.get("TargetMode") != "External"}


class Book:
    """The parts of a workbook this script reads or edits."""

    def __init__(self, path):
        self.z = zipfile.ZipFile(path)
        self.wb = etree.fromstring(self.z.read("xl/workbook.xml"))
        wrels = rels_of(self.z, "xl/workbook.xml")
        self.sheets = []   # (name, part, state)
        for sh in self.wb.iter(s("sheet")):
            rid = sh.get(f"{{{R}}}id")
            if rid in wrels and wrels[rid][0] == "worksheet":
                self.sheets.append((sh.get("name"), wrels[rid][1], sh.get("state", "visible")))
        self.sst_part = next((t for k, t in wrels.values() if k == "sharedStrings"), None)
        self.sst = etree.fromstring(self.z.read(self.sst_part)) if self.sst_part else None
        self.strings = [self.si_text(si) for si in self.sst.findall(s("si"))] if self.sst is not None else []
        self.trees = {}

    @staticmethod
    def si_text(si):
        return "".join(t.text or "" for t in si.iter(s("t")) if t.getparent().tag != s("rPh"))

    def tree(self, part):
        if part not in self.trees:
            self.trees[part] = etree.fromstring(self.z.read(part))
        return self.trees[part]

    def sheet(self, name):
        for n, part, _ in self.sheets:
            if n == name:
                return part
        raise KeyError(f"no sheet named {name!r} (sheets: {', '.join(n for n, _, _ in self.sheets)})")

    def cell_value(self, c):
        """(kind, value, formula) of a <c>: kind number|text|bool|error|empty."""
        t = c.get("t", "n")
        f = c.find(s("f"))
        formula = None
        if f is not None:
            formula = "=" + (f.text or "") if f.text else ("(shared formula)" if f.get("t") == "shared" else "")
        v = c.find(s("v"))
        if t == "inlineStr":
            is_ = c.find(s("is"))
            return "text", self.si_text(is_) if is_ is not None else "", formula
        if v is None or v.text is None:
            return "empty", None, formula
        if t == "s":
            i = int(v.text)
            return "text", self.strings[i] if i < len(self.strings) else "", formula
        if t in ("str",):
            return "text", v.text, formula
        if t == "b":
            return "bool", v.text == "1", formula
        if t == "e":
            return "error", v.text, formula
        try:
            x = float(v.text)
            return "number", int(x) if x.is_integer() and "E" not in v.text.upper() and "." not in v.text else x, formula
        except ValueError:
            return "text", v.text, formula


# ---------------------------------------------------------------- dump

def sheet_features(book, name, part, state):
    root = book.tree(part)
    rels = rels_of(book.z, part)
    dim = root.find(s("dimension"))
    feats = {"name": name, "state": state, "used_range": dim.get("ref") if dim is not None else ""}
    tables = []
    for k, t in rels.values():
        if k == "table":
            tr = etree.fromstring(book.z.read(t))
            tables.append({"name": tr.get("displayName") or tr.get("name"), "range": tr.get("ref"),
                           "columns": [c.get("name") for c in tr.iter(s("tableColumn"))]})
    if tables:
        feats["tables"] = tables
    merges = [m.get("ref") for m in root.iter(s("mergeCell"))]
    if merges:
        feats["merged"] = merges
    for key, tag in (("validations", "dataValidation"), ("conditional_formats", "cfRule"), ("hyperlinks", "hyperlink")):
        n = len(list(root.iter(s(tag))))
        if n:
            feats[key] = n
    pane = root.find(f".//{s('pane')}")
    if pane is not None and pane.get("state") in ("frozen", "frozenSplit"):
        feats["frozen_at"] = pane.get("topLeftCell")
    if root.find(s("sheetProtection")) is not None:
        feats["protected"] = True
    drawings = [t for k, t in rels.values() if k == "drawing"]
    charts = 0
    for d in drawings:
        charts += sum(1 for k, _ in rels_of(book.z, d).values() if k == "chart")
    if charts:
        feats["charts"] = charts
    for key, kind in (("pivot_tables", "pivotTable"), ("comments", "comments")):
        n = sum(1 for k, _ in rels.values() if k == kind)
        if n:
            feats[key] = n
    return feats


def cmd_dump(path, as_json, only, max_rows):
    b = Book(path)
    names = []
    dn = b.wb.find(s("definedNames"))
    for d in (dn if dn is not None else []):
        item = {"name": d.get("name"), "refers_to": d.text}
        if d.get("localSheetId") is not None:
            item["sheet"] = b.sheets[int(d.get("localSheetId"))][0] if int(d.get("localSheetId")) < len(b.sheets) else d.get("localSheetId")
        if d.get("hidden") == "1":
            item["hidden"] = True
        names.append(item)
    out = {"sheets": [], "defined_names": names}
    errors = []
    for name, part, state in b.sheets:
        if only and name != only:
            continue
        feats = sheet_features(b, name, part, state)
        cells, nrows = [], 0
        for row in b.tree(part).iter(s("row")):
            nrows += 1
            for c in row.iter(s("c")):
                kind, val, formula = b.cell_value(c)
                if kind == "empty" and not formula:
                    continue
                item = {"cell": c.get("r"), "value": val}
                if formula:
                    item["formula"] = formula
                if kind == "error":
                    errors.append(f"{name}!{c.get('r')} {val}")
                if nrows <= max_rows or as_json:
                    cells.append(item)
        feats["rows"] = nrows
        feats["cells"] = cells
        out["sheets"].append(feats)
    if as_json:
        print(json.dumps(out, ensure_ascii=False, indent=1, default=str))
    else:
        if names:
            print("Defined names: " + "; ".join(f"{n['name']}{' (' + n['sheet'] + ')' if n.get('sheet') else ''}"
                                               f"{' [hidden]' if n.get('hidden') else ''} = {n['refers_to']}" for n in names))
        for f in out["sheets"]:
            extra = {k: v for k, v in f.items() if k not in ("name", "state", "used_range", "cells", "rows")}
            print(f"\n## {f['name']}{' [' + f['state'] + ']' if f['state'] != 'visible' else ''} {f['used_range']}"
                  + (" " + json.dumps(extra, ensure_ascii=False) if extra else ""))
            by_row = {}
            for c in f["cells"]:
                by_row.setdefault(split_ref(c["cell"])[1], []).append(c)
            for r in sorted(by_row):
                parts = []
                for c in by_row[r]:
                    v = c["value"]
                    v = "" if v is None else (repr(v) if isinstance(v, str) else format(v, ".15g") if isinstance(v, float) else str(v))
                    if c.get("formula"):
                        v = v if v != "" else "(no cached result)"
                        parts.append(f"{c['cell']}: {c['formula']} → {v}")
                    else:
                        parts.append(f"{c['cell']}: {v}")
                print("  " + " | ".join(parts)[:400])
            if f["rows"] > max_rows:
                print(f"  … {f['rows'] - max_rows} more rows (--rows N or --json for all)")
    done(True, sheets=len(out["sheets"]), defined_names=len(names), cached_errors=errors[:50])


# ---------------------------------------------------------------- edits

def find_cell(sheet_root, ref, create=True):
    col, rown = split_ref(ref)
    data = sheet_root.find(s("sheetData"))
    row = None
    for rw in data.findall(s("row")):
        rn = int(rw.get("r"))
        if rn == rown:
            row = rw
            break
        if rn > rown:
            if not create:
                return None
            row = etree.Element(s("row")); row.set("r", str(rown))
            rw.addprevious(row)
            break
    if row is None:
        if not create:
            return None
        row = etree.SubElement(data, s("row")); row.set("r", str(rown))
    ref = f"{col}{rown}"
    cn = col_num(col)
    for c in row.findall(s("c")):
        ccol, _ = split_ref(c.get("r"))
        if c.get("r") == ref:
            return c
        if col_num(ccol) > cn:
            if not create:
                return None
            new = etree.Element(s("c")); new.set("r", ref)
            c.addprevious(new)
            return new
    if not create:
        return None
    new = etree.SubElement(row, s("c")); new.set("r", ref)
    return new


def grow_dimension(root, ref):
    dim = root.find(s("dimension"))
    if dim is None:
        return
    col, rown = split_ref(ref)
    a, _, b = (dim.get("ref") or "A1").partition(":")
    b = b or a
    (c1, r1), (c2, r2) = split_ref(a), split_ref(b)
    nc1, nc2 = min(col_num(c1), col_num(col)), max(col_num(c2), col_num(col))
    dim.set("ref", f"{col_letters(nc1)}{min(r1, rown)}:{col_letters(nc2)}{max(r2, rown)}")


class Strings:
    """Shared-string table, appended to when a new text is needed."""

    def __init__(self, book):
        self.b = book
        self.changed = False
        if book.sst is None:
            book.sst = etree.Element(s("sst"), nsmap={None: S})
            book.sst_part = "xl/sharedStrings.xml"
            self.new_part = True
        else:
            self.new_part = False
        self.index = {t: i for i, t in enumerate(book.strings)}

    def add(self, text):
        if text in self.index:
            return self.index[text]
        si = etree.SubElement(self.b.sst, s("si"))
        t = etree.SubElement(si, s("t")); t.text = text
        if text != text.strip():
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        self.b.strings.append(text)
        self.index[text] = len(self.b.strings) - 1
        self.changed = True
        return self.index[text]

    def finish(self):
        if self.changed:
            self.b.sst.set("uniqueCount", str(len(self.b.sst.findall(s("si")))))


def set_value(c, value, strings):
    for ch in list(c):
        if ch.tag in (s("f"), s("v"), s("is")):
            c.remove(ch)
    for a in ("t",):
        if a in c.attrib:
            del c.attrib[a]
    if value is None:
        return
    if isinstance(value, bool):
        c.set("t", "b"); etree.SubElement(c, s("v")).text = "1" if value else "0"
    elif isinstance(value, (int, float)):
        etree.SubElement(c, s("v")).text = repr(value) if isinstance(value, float) else str(value)
    else:
        c.set("t", "s"); etree.SubElement(c, s("v")).text = str(strings.add(str(value)))


def set_formula(c, formula):
    f0 = c.find(s("f"))
    if f0 is not None and f0.get("t") == "shared" and f0.get("ref"):
        raise ValueError(f"{c.get('r')} holds the shared formula for {f0.get('ref')}: changing it would change those "
                         "cells too; edit them one by one or in GridCraft")
    for ch in list(c):
        if ch.tag in (s("f"), s("v"), s("is")):
            c.remove(ch)
    if "t" in c.attrib:
        del c.attrib["t"]
    f = etree.Element(s("f")); f.text = formula[1:] if formula.startswith("=") else formula
    c.insert(0, f)


def cmd_set(path, edits_path, out, recalc):
    if Path(out).resolve() == Path(path).resolve():
        done(False, error="OUT must be a new file; never write over the input")
    edits = json.loads(Path(edits_path).read_text(encoding="utf-8"))
    if not isinstance(edits, list):
        done(False, error="EDITS.json must be a list")
    b = Book(path)
    strings = Strings(b)
    changed, report = set(), []
    for k, ed in enumerate(edits):
        try:
            if "find" in ed:
                needle, repl = ed["find"], ed.get("replace")
                if not needle or repl is None:
                    raise ValueError("find needs a non-empty text and a replace")
                count = 0
                for name, part, _ in b.sheets:
                    if ed.get("sheet") and name != ed["sheet"]:
                        continue
                    root = b.tree(part)
                    for c in root.iter(s("c")):
                        if c.find(s("f")) is not None:
                            continue
                        kind, val, _ = b.cell_value(c)
                        if kind == "text" and needle in val:
                            set_value(c, val.replace(needle, repl), strings)
                            count += 1
                            changed.add(part)
                report.append({"edit": k, "find": needle, "status": "applied" if count else "not_found", "count": count})
            else:
                part = b.sheet(ed["sheet"])
                root = b.tree(part)
                c = find_cell(root, ed["cell"])
                if "formula" in ed:
                    set_formula(c, str(ed["formula"]))
                else:
                    set_value(c, ed.get("value"), strings)
                grow_dimension(root, ed["cell"])
                changed.add(part)
                report.append({"edit": k, "cell": f"{ed['sheet']}!{ed['cell'].upper()}", "status": "applied"})
        except (KeyError, ValueError) as e:
            report.append({"edit": k, "status": "error", "error": str(e).strip('"')})
    strings.finish()
    bad = [r for r in report if r["status"] != "applied"]
    if not changed:
        done(False, error="nothing changed", problems=bad)
    tmp = Path(out).with_name(Path(out).name + ".part")
    write_package(b, tmp, changed, strings)
    res = {}
    if recalc:
        try:
            res = recalc_file(tmp, Path(out))
        except Exception as e:   # the edits are kept; the cached results are stale but Excel recalculates
            tmp.replace(out)
            done(False, output=str(out), applied=len(report) - len(bad), problems=bad,
                 error=f"edits saved, but the recalculation failed: {e}", hint="Excel recalculates on open")
        tmp.unlink(missing_ok=True)
    else:
        tmp.replace(out)
    if res.get("formula_errors"):
        res["warning"] = "some formulas now give an error: fix them or tell the user"
    done(not bad and not res.get("formula_errors"), output=str(out), applied=len(report) - len(bad), problems=bad, **res)


def force_full_calc(wb):
    cp = wb.find(s("calcPr"))
    if cp is None:
        cp = etree.Element(s("calcPr"))
        anchor = next((ch for ch in wb if etree.QName(ch).localname in
                       ("oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes",
                        "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst")), None)
        (anchor.addprevious(cp) if anchor is not None else wb.append(cp))
    cp.set("fullCalcOnLoad", "1")


def write_package(b, dest, changed, strings=None, calc=True):
    """Copy the package, replacing only the changed parts (and workbook.xml for the calc flag)."""
    parts = {p: b.trees[p] for p in changed}
    if calc:
        force_full_calc(b.wb)
        parts["xl/workbook.xml"] = b.wb
    if strings is not None and strings.changed:
        parts[b.sst_part] = b.sst
    with zipfile.ZipFile(dest, "w", zipfile.ZIP_DEFLATED) as zo:
        names = b.z.namelist()
        for it in map(copy.copy, b.z.infolist()):
            if it.filename in parts:
                zo.writestr(it, etree.tostring(parts[it.filename], xml_declaration=True, encoding="UTF-8", standalone=True))
            elif it.filename == "xl/calcChain.xml" and calc:
                continue   # rebuilt by Excel; a stale chain can make Excel "repair" the file
            elif it.filename in ("[Content_Types].xml", "xl/_rels/workbook.xml.rels") and calc and "xl/calcChain.xml" in names:
                data = b.z.read(it.filename).decode("utf-8")
                data = re.sub(r'<Override[^>]*PartName="/xl/calcChain\.xml"[^>]*/>', "", data)
                data = re.sub(r'<Relationship[^>]*Target="(?:/xl/)?calcChain\.xml"[^>]*/>', "", data)
                zo.writestr(it, data.encode("utf-8"))
            else:
                zo.writestr(it, b.z.read(it.filename))
        if strings is not None and strings.new_part and strings.changed:
            zo.writestr(b.sst_part, etree.tostring(b.sst, xml_declaration=True, encoding="UTF-8", standalone=True))
    if strings is not None and strings.new_part and strings.changed:
        add_sst_part(dest)


def add_sst_part(path):
    """Register a new sharedStrings part (content type and workbook relationship)."""
    tmp = Path(str(path) + ".sst")
    with zipfile.ZipFile(path) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in map(copy.copy, zi.infolist()):
            d = zi.read(it.filename)
            if it.filename == "[Content_Types].xml" and b"sharedStrings" not in d:
                d = d.replace(b"</Types>", b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/'
                              b'vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
            if it.filename == "xl/_rels/workbook.xml.rels" and b"sharedStrings" not in d:
                d = d.replace(b"</Relationships>", b'<Relationship Id="rIdSst1" Type="http://schemas.openxmlformats.org/'
                              b'officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>')
            zo.writestr(it, d)
    tmp.replace(path)


# ---------------------------------------------------------------- recalculation (GridCraft)

def computed_values(path):
    """{sheet: {ref: value}} for every formula cell, as GridCraft calculates them."""
    from mcpclient import App
    import officeconfig as oc
    import os
    work = Path(os.path.expanduser(oc.get("OFFICE_WORK_DIR", "~/.local/share/claude-office-skills/work")))
    work.mkdir(parents=True, exist_ok=True)
    stage = Path(tempfile.mkdtemp(prefix="xlsx-recalc-", dir=work))
    try:
        copy = stage / "book.xlsx"
        shutil.copyfile(path, copy)
        b = Book(path)
        out = {}
        with App("gridcraft", stage, client="xlsx_ops") as g:
            g.tool("open_workbook", path=str(copy))
            for name, part, _ in b.sheets:
                refs = [c.get("r") for c in b.tree(part).iter(s("c")) if c.find(s("f")) is not None]
                bands = {}
                for r in refs:   # read in bands of 500 rows: one read_range of a sparse huge sheet is slow
                    bands.setdefault((split_ref(r)[1] - 1) // 500, []).append(r)
                got = {}
                for band in bands.values():
                    cols = [col_num(split_ref(r)[0]) for r in band]
                    rows = [split_ref(r)[1] for r in band]
                    c0, r0 = min(cols), min(rows)
                    rng = f"{col_letters(c0)}{r0}:{col_letters(max(cols))}{max(rows)}"
                    vals = (g.tool("read_range", sheet=name, range=rng) or {}).get("values", [])
                    for r in band:
                        cc, rr = col_num(split_ref(r)[0]) - c0, split_ref(r)[1] - r0
                        try:
                            got[r] = vals[rr][cc]
                        except (IndexError, TypeError):
                            pass
                out[name] = got
        return out
    finally:
        shutil.rmtree(stage, ignore_errors=True)


def store_value(c, val):
    """Write a computed result as a formula cell's cached value."""
    v = c.find(s("v"))
    if v is None:
        v = etree.SubElement(c, s("v"))
    for a in ("t",):
        if a in c.attrib:
            del c.attrib[a]
    if isinstance(val, dict) and "error" in val:
        c.set("t", "e"); v.text = str(val["error"])
    elif isinstance(val, bool):
        c.set("t", "b"); v.text = "1" if val else "0"
    elif isinstance(val, (int, float)):
        v.text = str(int(val)) if isinstance(val, float) and val.is_integer() and abs(val) < 1e15 else repr(val)
    elif val is None:
        c.remove(v)
    else:
        c.set("t", "str"); v.text = str(val)


def compare(old, new):
    if isinstance(new, dict):
        new = new.get("error")
    if isinstance(old, float) and isinstance(new, (int, float)):
        return abs(old - new) <= 1e-9 * max(1, abs(old))
    return old == new


def recalc_file(src, out, force=True):
    """Copy src to out with every formula's cached value recalculated. -> report."""
    vals = computed_values(src)
    b = Book(src)
    changed, diffs, errors, missing = set(), [], [], []
    for name, part, _ in b.sheets:
        got = vals.get(name, {})
        for c in b.tree(part).iter(s("c")):
            if c.find(s("f")) is None:
                continue
            ref = c.get("r")
            if ref not in got:
                missing.append(f"{name}!{ref}")
                continue
            kind, old, _ = b.cell_value(c)
            new = got[ref]
            if isinstance(new, dict) and new.get("error") in ("#NAME?",) and kind != "error" and old is not None:
                missing.append(f"{name}!{ref}")   # a function GridCraft lacks: keep Excel's own result
                continue
            if isinstance(new, dict) and "error" in new:
                errors.append({"cell": f"{name}!{ref}", "error": new["error"], "formula": "=" + (c.find(s("f")).text or "")})
            if isinstance(new, float) and new.is_integer() and abs(new) < 1e15:
                new = int(new)
            if compare(old, new) and (kind == "error") == isinstance(new, dict):
                continue   # cached result already right: leave the part untouched
            diffs.append({"cell": f"{name}!{ref}", "before": old, "after": new.get("error") if isinstance(new, dict) else new})
            store_value(c, new)
            changed.add(part)
    tmp = Path(out).with_name(Path(out).name + ".recalc")
    write_package(b, tmp, changed, calc=bool(changed) or force)
    tmp.replace(out)
    return {"recalculated": sum(len(v) for v in vals.values()), "results_changed": diffs[:100],
            "formula_errors": errors[:100], "not_recalculated": missing[:50]}


def cmd_recalc(path, out):
    if Path(out).resolve() == Path(path).resolve():
        done(False, error="OUT must be a new file; never write over the input")
    try:
        res = recalc_file(Path(path), Path(out))
    except FileNotFoundError as e:
        done(False, error=str(e))
    done(not res["formula_errors"], output=str(out), **res)


def preview(path, png, pages=3):
    """Render `path` to one PNG (first `pages` pages stacked). -> {"image", "pages"}"""
    import os
    import subprocess
    import officeconfig as oc
    from PIL import Image
    if not shutil.which("pdftoppm"):
        raise FileNotFoundError("pdftoppm (poppler-utils) is needed for previews")
    work = Path(os.path.expanduser(oc.get("OFFICE_WORK_DIR", "~/.local/share/claude-office-skills/work")))
    work.mkdir(parents=True, exist_ok=True)
    tmp = Path(tempfile.mkdtemp(prefix="xlsx-preview-", dir=work))
    try:
        pdf = tmp / "book.pdf"
        r = subprocess.run([sys.executable, "-I", str(PLUGIN / "scripts" / "oo_render"), str(path), str(pdf)],
                           capture_output=True, text=True, timeout=300)
        if not pdf.exists():
            raise RuntimeError("render failed: " + (r.stdout + r.stderr).strip()[-300:])
        subprocess.run(["pdftoppm", "-r", "70", "-png", "-f", "1", "-l", str(pages), str(pdf), str(tmp / "p")],
                       check=True, capture_output=True, timeout=120)
        imgs = []
        for x in sorted(tmp.glob("p-*.png")):
            im = Image.open(x).convert("RGB")
            box = Image.eval(im, lambda v: 255 - v).getbbox()   # crop the blank margins
            if box:
                im = im.crop((max(box[0] - 12, 0), max(box[1] - 12, 0), min(box[2] + 12, im.width), min(box[3] + 12, im.height)))
            imgs.append(im)
        w = max(i.width for i in imgs)
        sheet = Image.new("RGB", (w, sum(i.height for i in imgs) + 8 * (len(imgs) - 1)), "#888888")
        y = 0
        for i in imgs:
            sheet.paste(i, (0, y)); y += i.height + 8
        Path(png).parent.mkdir(parents=True, exist_ok=True)
        sheet.save(png)
        return {"image": str(png), "pages": len(imgs)}
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def cmd_check(path):
    vals = computed_values(Path(path))
    b = Book(path)
    errors, diffs = [], []
    for name, part, _ in b.sheets:
        for c in b.tree(part).iter(s("c")):
            if c.find(s("f")) is None or c.get("r") not in vals.get(name, {}):
                continue
            new = vals[name][c.get("r")]
            kind, old, _ = b.cell_value(c)
            if isinstance(new, dict) and "error" in new:
                errors.append({"cell": f"{name}!{c.get('r')}", "error": new["error"], "formula": "=" + (c.find(s("f")).text or "")})
            if not compare(old, new):
                diffs.append({"cell": f"{name}!{c.get('r')}", "cached": old, "calculated": new.get("error") if isinstance(new, dict) else new})
    done(not errors, formulas=sum(len(v) for v in vals.values()), formula_errors=errors[:100],
         cached_differs=diffs[:100], cached_differs_count=len(diffs))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    d = sub.add_parser("dump"); d.add_argument("file"); d.add_argument("--json", action="store_true")
    d.add_argument("--sheet"); d.add_argument("--rows", type=int, default=40)
    e = sub.add_parser("set"); e.add_argument("file"); e.add_argument("edits"); e.add_argument("-o", "--output", required=True)
    e.add_argument("--no-recalc", action="store_true")
    r = sub.add_parser("recalc"); r.add_argument("file"); r.add_argument("-o", "--output", required=True)
    c = sub.add_parser("check"); c.add_argument("file")
    v = sub.add_parser("preview"); v.add_argument("file"); v.add_argument("png"); v.add_argument("--pages", type=int, default=3)
    a = ap.parse_args()
    if not zipfile.is_zipfile(a.file):
        done(False, error="not an .xlsx/.xlsm (zip) file; convert .xls/.ods first (office-convert)", file=a.file)
    if a.cmd == "dump":
        cmd_dump(a.file, a.json, a.sheet, a.rows)
    elif a.cmd == "set":
        cmd_set(a.file, a.edits, a.output, not a.no_recalc)
    elif a.cmd == "recalc":
        cmd_recalc(a.file, a.output)
    elif a.cmd == "preview":
        try:
            done(True, **preview(Path(a.file), Path(a.png), a.pages))
        except Exception as e:
            done(False, error=str(e))
    else:
        cmd_check(a.file)


if __name__ == "__main__":
    main()
