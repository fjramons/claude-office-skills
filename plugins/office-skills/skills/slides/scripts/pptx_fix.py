# /// script
# requires-python = ">=3.10"
# dependencies = ["lxml>=5,<7", "openpyxl>=3.1,<4"]
# ///
"""pptx_fix - make a .pptx written by DeckCraft (or another alpha app) open cleanly in
PowerPoint / Microsoft 365. Only the parts that need it are rewritten.

Usage: pptx_fix.py IN.pptx -o OUT.pptx [--check]

  - SVG pictures without a PNG fallback get one (PowerPoint shows the SVG, older Office and
    other apps the PNG), as PowerPoint itself writes them (a:blip + asvg:svgBlip).
  - Charts get the workbook PowerPoint needs for "Edit Data" (built from the chart's own
    cached values) when they have none.
  - A chart title that is only the app's default placeholder ("Chart Title") is removed.
  - Charts are made readable: whole numbers from 1,000 up get a thousands separator (shown in
    the viewer's language: 38.400 or 38,400), chart text gets a slide-sized default (14 pt)
    instead of 10 pt, and a one-series bar or line chart that shows its values on the bars
    hides the value axis.
--check reports what would change without writing (exit 0 even when there is something to fix).
Last line: RESULT_OK {json} or RESULT_ERROR {json}.
"""
import argparse
import io
import json
import posixpath
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from lxml import etree

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
ASVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
SVG_EXT = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
IMG_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
PKG_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package"
XLSX_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
DEFAULT_TITLES = {"Chart Title", "T\u00edtulo del gr\u00e1fico", "Titre du graphique", "Diagrammtitel"}


def result(ok, **kw):
    print(("RESULT_OK " if ok else "RESULT_ERROR ") + json.dumps(kw, ensure_ascii=False))
    sys.exit(0 if ok else 1)


def xml(data):
    return etree.fromstring(data)


def ser(el):
    return etree.tostring(el, xml_declaration=True, encoding="UTF-8", standalone=True)


def rels_name(part):
    d, b = posixpath.split(part)
    return posixpath.join(d, "_rels", b + ".rels")


def resolve(part, target):
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


def svg_to_png(svg: bytes, width_px: int) -> bytes:
    with tempfile.TemporaryDirectory() as t:
        src, dst = Path(t) / "in.svg", Path(t) / "out.png"
        src.write_bytes(svg)
        tries = []
        if shutil.which("rsvg-convert"):
            tries.append(["rsvg-convert", "-w", str(width_px), "-o", str(dst), str(src)])
        if shutil.which("inkscape"):
            tries.append(["inkscape", str(src), "--export-type=png", f"--export-filename={dst}", f"--export-width={width_px}"])
        if shutil.which("flatpak"):
            tries.append(["flatpak", "run", "--filesystem=" + t, "org.inkscape.Inkscape", str(src),
                          "--export-type=png", f"--export-filename={dst}", f"--export-width={width_px}"])
        for cmd in tries:
            try:
                subprocess.run(cmd, capture_output=True, timeout=120)
            except Exception:
                continue
            if dst.is_file() and dst.stat().st_size:
                return dst.read_bytes()
    raise RuntimeError("no SVG renderer (rsvg-convert or Inkscape) to make the PNG fallback")


def next_rid(rels):
    ids = {r.get("Id") for r in rels}
    return next(f"rId{k}" for k in range(1, 100000) if f"rId{k}" not in ids)


def ensure_default(ct, ext, ctype):
    if not any(d.get("Extension", "").lower() == ext for d in ct.findall(f"{{{CT}}}Default")):
        d = etree.SubElement(ct, f"{{{CT}}}Default")
        d.set("Extension", ext); d.set("ContentType", ctype)
        ct.insert(0, d)


def free_name(names, pattern):
    k = 1
    while pattern.format(k) in names:
        k += 1
    return pattern.format(k)


def fix_svgs(z, parts, names, ct, fixed):
    for part in [n for n in names if re.match(r"ppt/(slides|slideLayouts|slideMasters)/[^/]+\.xml$", n)]:
        root = parts.get(part) or xml(z.read(part))
        rn = rels_name(part)
        if rn not in names:
            continue
        rels = parts.get(rn) or xml(z.read(rn))
        rmap = {r.get("Id"): r for r in rels}
        changed = False
        for blip in root.iter(f"{{{A}}}blip"):
            rid = blip.get(f"{{{R}}}embed")
            rel = rmap.get(rid)
            if rel is None or not rel.get("Target", "").lower().endswith(".svg"):
                continue
            svg_part = resolve(part, rel.get("Target"))
            ext = blip.getparent().getparent().find(f".//{{{A}}}ext")
            cx = int(ext.get("cx")) if ext is not None and ext.get("cx") else 2540000
            width_px = max(64, min(2400, round(cx / 12700 * 2)))
            png = svg_to_png(z.read(svg_part), width_px)
            png_name = free_name(names | set(parts), "ppt/media/image_svgfallback{}.png")
            parts[png_name] = png
            new = etree.SubElement(rels, f"{{{PKG}}}Relationship")
            new_id = next_rid(rels)
            new.set("Id", new_id); new.set("Type", IMG_REL)
            new.set("Target", posixpath.relpath(png_name, posixpath.dirname(part)))
            blip.set(f"{{{R}}}embed", new_id)
            lst = blip.find(f"{{{A}}}extLst")
            if lst is None:
                lst = etree.SubElement(blip, f"{{{A}}}extLst")
            e = etree.SubElement(lst, f"{{{A}}}ext"); e.set("uri", SVG_EXT)
            sb = etree.SubElement(e, f"{{{ASVG}}}svgBlip", nsmap={"asvg": ASVG})
            sb.set(f"{{{R}}}embed", rid)
            changed = True
            fixed["svg_png_fallback"] = fixed.get("svg_png_fallback", 0) + 1
        if changed:
            parts[part] = root
            parts[rn] = rels
            ensure_default(ct, "png", "image/png")
            ensure_default(ct, "svg", "image/svg+xml")


def cell_refs(f):
    """'Sheet1!$A$2:$A$4' -> (sheet, [(col, row), …])"""
    m = re.match(r"^'?([^'!]+)'?!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$", f or "")
    if not m:
        return None, []
    from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl
    sh, c1, r1, c2, r2 = m.groups()
    c2, r2 = c2 or c1, r2 or r1
    cells = [(gl(c), r) for c in range(ci(c1), ci(c2) + 1) for r in range(int(r1), int(r2) + 1)]
    return sh, cells


def workbook_for(chart):
    from openpyxl import Workbook
    wb = Workbook()
    sheets = {}
    wrote = 0
    for ref in chart.iter(f"{{{C}}}strRef", f"{{{C}}}numRef"):
        f = ref.findtext(f"{{{C}}}f")
        sh, cells = cell_refs(f)
        if not sh:
            continue
        if sh not in sheets:   # the first sheet named in the chart reuses the workbook's first sheet
            if not sheets:
                wb.active.title = sh
                sheets[sh] = wb.active
            else:
                sheets[sh] = wb.create_sheet(sh)
        cache = ref.find(f"{{{C}}}strCache") if ref.tag == f"{{{C}}}strRef" else ref.find(f"{{{C}}}numCache")
        if cache is None:
            continue
        pts = {int(p.get("idx")): p.findtext(f"{{{C}}}v") for p in cache.findall(f"{{{C}}}pt")}
        for i, (col, row) in enumerate(cells):
            v = pts.get(i)
            if v is None:
                continue
            if ref.tag == f"{{{C}}}numRef":
                try:
                    v = float(v); v = int(v) if v.is_integer() else v
                except ValueError:
                    pass
            sheets[sh][f"{col}{row}"] = v
            wrote += 1
    if not wrote:
        return None
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


CHART_TAIL = ("printSettings", "userShapes", "extLst")


def c(tag):
    return f"{{{C}}}{tag}"


def readable_chart(root, fixed):
    changed = False
    # thousands separator for whole numbers >= 1000 (format code shown in the viewer's locale)
    for ser_ in root.iter(c("ser")):
        cache = ser_.find(f"{c('val')}/{c('numRef')}/{c('numCache')}")
        if cache is None:
            continue
        fc = cache.find(c("formatCode"))
        vals = []
        for v in cache.iter(c("v")):
            try:
                vals.append(float(v.text))
            except (TypeError, ValueError):
                pass
        if vals and all(v == int(v) for v in vals) and max(abs(v) for v in vals) >= 1000 \
                and (fc is None or fc.text in (None, "General")):
            if fc is None:
                fc = etree.Element(c("formatCode")); cache.insert(0, fc)
            fc.text = "#,##0"
            for dl in [ser_.find(c("dLbls")), ser_.getparent().find(c("dLbls"))]:
                if dl is not None and dl.find(c("numFmt")) is None:
                    nf = etree.Element(c("numFmt")); nf.set("formatCode", "#,##0"); nf.set("sourceLinked", "0")
                    dl.insert(0, nf)
            for ax in root.iter(c("valAx")):
                nf = ax.find(c("numFmt"))
                if nf is not None and nf.get("formatCode") == "General":
                    nf.set("formatCode", "#,##0"); nf.set("sourceLinked", "0")
            changed = True
            fixed["chart_number_format"] = fixed.get("chart_number_format", 0) + 1
    # slide-sized text (no txPr: viewers use 10 pt, unreadable on a slide)
    if root.find(c("txPr")) is None:
        tx = etree.fromstring(f'<c:txPr xmlns:c="{C}" xmlns:a="{A}"><a:bodyPr/><a:lstStyle/><a:p><a:pPr>'
                              '<a:defRPr sz="1400"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>')
        nxt = next((ch for ch in root if etree.QName(ch).localname in ("externalData", "printSettings", "userShapes", "extLst")), None)
        (nxt.addprevious(tx) if nxt is not None else root.append(tx))
        changed = True
        fixed["chart_text_size"] = fixed.get("chart_text_size", 0) + 1
    # values on the bars of a one-series chart: the value axis only repeats them
    for kind in ("barChart", "lineChart"):
        for ch in root.iter(c(kind)):
            sers = ch.findall(c("ser"))
            dl = ch.find(c("dLbls"))
            sv = dl.find(c("showVal")) if dl is not None else None
            if len(sers) == 1 and sv is not None and sv.get("val") == "1":
                for ax in root.iter(c("valAx")):
                    d = ax.find(c("delete"))
                    if d is not None and d.get("val") != "1":
                        d.set("val", "1")
                        changed = True
                        fixed["chart_value_axis_hidden"] = fixed.get("chart_value_axis_hidden", 0) + 1
    return changed


def fix_charts(z, parts, names, ct, fixed):
    for part in [n for n in names if re.match(r"ppt/charts/chart[^/]*\.xml$", n)]:
        root = parts.get(part) or xml(z.read(part))
        changed = False
        chart = root.find(f"{{{C}}}chart")
        title = chart.find(f"{{{C}}}title") if chart is not None else None
        if title is not None:
            txt = "".join(t.text or "" for t in title.iter(f"{{{A}}}t")).strip()
            if txt in DEFAULT_TITLES:
                chart.remove(title)
                atd = chart.find(f"{{{C}}}autoTitleDeleted")
                if atd is None:
                    atd = etree.Element(f"{{{C}}}autoTitleDeleted"); chart.insert(0, atd)
                atd.set("val", "1")
                changed = True
                fixed["default_chart_title_removed"] = fixed.get("default_chart_title_removed", 0) + 1
        if readable_chart(root, fixed):
            changed = True
        if root.find(f"{{{C}}}externalData") is None:
            data = workbook_for(root)
            if data:
                rn = rels_name(part)
                rels = parts.get(rn) if rn in parts else (xml(z.read(rn)) if rn in names else etree.Element(f"{{{PKG}}}Relationships", nsmap={None: PKG}))
                xl_name = free_name(names | set(parts), "ppt/embeddings/Microsoft_Excel_Worksheet{}.xlsx")
                parts[xl_name] = data
                rid = next_rid(rels)
                r = etree.SubElement(rels, f"{{{PKG}}}Relationship")
                r.set("Id", rid); r.set("Type", PKG_REL); r.set("Target", posixpath.relpath(xl_name, posixpath.dirname(part)))
                parts[rn] = rels
                ed = etree.Element(f"{{{C}}}externalData"); ed.set(f"{{{R}}}id", rid)
                au = etree.SubElement(ed, f"{{{C}}}autoUpdate"); au.set("val", "0")
                nxt = next((c for c in root if etree.QName(c).localname in CHART_TAIL), None)
                (nxt.addprevious(ed) if nxt is not None else root.append(ed))
                ensure_default(ct, "xlsx", XLSX_CT)
                changed = True
                fixed["chart_workbook_added"] = fixed.get("chart_workbook_added", 0) + 1
        if changed:
            parts[part] = root


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input")
    ap.add_argument("-o", "--output")
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args()
    src = Path(a.input)
    if not zipfile.is_zipfile(src):
        result(False, error="not a .pptx (zip) file", file=str(src))
    if not a.check:
        if not a.output:
            result(False, error="-o OUT is required (or --check)")
        if Path(a.output).resolve() == src.resolve():
            result(False, error="OUT must be a new file; never write over the input")
    parts, fixed = {}, {}
    with zipfile.ZipFile(src) as z:
        names = set(z.namelist())
        ct = xml(z.read("[Content_Types].xml"))
        try:
            fix_svgs(z, parts, names, ct, fixed)
        except RuntimeError as e:
            result(False, error=str(e))
        fix_charts(z, parts, names, ct, fixed)
        if a.check:
            result(True, would_fix=fixed)
        parts["[Content_Types].xml"] = ct
        out = Path(a.output)
        tmp = out.with_name(out.name + ".part")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
            for it in z.infolist():
                if it.filename in parts and fixed:
                    v = parts.pop(it.filename)
                    zo.writestr(it, v if isinstance(v, bytes) else ser(v))
                else:
                    zo.writestr(it, z.read(it.filename))
            if fixed:
                for n, v in parts.items():
                    if n not in names:
                        zo.writestr(n, v if isinstance(v, bytes) else ser(v))
        tmp.replace(out)
    result(True, output=str(out), fixed=fixed)


if __name__ == "__main__":
    main()
