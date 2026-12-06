# /// script
# requires-python = ">=3.10"
# dependencies = ["lxml>=5,<7"]
# ///
"""pptx_ops - read a .pptx and change its text with minimal XML edits (the rest of the package
is copied byte for byte: animations, transitions, SmartArt, media, macros stay as they were).

  dump FILE [--json]                     every slide: layout, title, each shape's text (tables
                                         cell by cell, groups included), pictures, charts, notes
  edit FILE EDITS.json -o OUT            find/replace in slides and notes (layouts and masters
                                         too with "where": "all")

EDITS.json is a list of {"find": "text", "replace": "new"} with optional "slides": [1, 3]
(1-based), "notes": true (also in speaker notes, default true), "where": "slides"|"all".
A match never crosses paragraphs; field text (slide numbers, dates) is never touched; only
the words that differ are rewritten, so bold or coloured words around them keep their format.
Each edit reports applied, not_found, in_field_or_split, or already_replaced (an earlier edit
took that text: not an error). Last line: RESULT_OK {json} or RESULT_ERROR {json}.
"""
import argparse
import json
import posixpath
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
XML_NS = "http://www.w3.org/XML/1998/namespace"


def a(t):
    return f"{{{A}}}{t}"


def p(t):
    return f"{{{P}}}{t}"


def done(ok, **kw):
    print(("RESULT_OK " if ok else "RESULT_ERROR ") + json.dumps(kw, ensure_ascii=False))
    sys.exit(0 if ok else 1)


def rels_of(z, part):
    d, b = posixpath.split(part)
    rn = posixpath.join(d, "_rels", b + ".rels")
    if rn not in z.namelist():
        return {}
    return {r.get("Id"): (r.get("Type").rsplit("/", 1)[-1], posixpath.normpath(posixpath.join(d, r.get("Target"))))
            for r in etree.fromstring(z.read(rn))}


def slide_parts(z):
    """Slide part names in presentation order."""
    pres = etree.fromstring(z.read("ppt/presentation.xml"))
    rels = rels_of(z, "ppt/presentation.xml")
    out = []
    lst = pres.find(p("sldIdLst"))
    for s in (lst if lst is not None else []):
        rid = s.get(f"{{{R}}}id")
        if rid in rels:
            out.append(rels[rid][1])
    return out


def para_text(par):
    out = []
    for el in par:
        if el.tag == a("r"):
            out.append(el.findtext(a("t")) or "")
        elif el.tag == a("br"):
            out.append("\v")
        elif el.tag == a("fld"):
            out.append(el.findtext(a("t")) or "")
    return "".join(out)


def body_text(txbody):
    return "\n".join(para_text(par) for par in txbody.findall(a("p")))


def shape_info(sp):
    tag = etree.QName(sp).localname
    nv = sp.find(".//" + p("cNvPr"))
    name = nv.get("name") if nv is not None else ""
    ph = sp.find(".//" + p("nvPr") + "/" + p("ph"))
    info = {"name": name}
    if ph is not None:
        info["placeholder"] = ph.get("type", "body")
    if tag == "sp":
        tb = sp.find(p("txBody"))
        info["kind"] = "text"
        info["text"] = body_text(tb) if tb is not None else ""
    elif tag == "pic":
        info["kind"] = "picture"
        if nv is not None and nv.get("descr"):
            info["alt"] = nv.get("descr")
    elif tag == "graphicFrame":
        tbl = sp.find(".//" + a("tbl"))
        if tbl is not None:
            info["kind"] = "table"
            info["rows"] = [[body_text(tc.find(a("txBody"))) if tc.find(a("txBody")) is not None else ""
                             for tc in tr.findall(a("tc"))] for tr in tbl.findall(a("tr"))]
        elif sp.find(".//" + f"{{{C}}}chart") is not None:
            info["kind"] = "chart"
        elif sp.find(".//{http://schemas.openxmlformats.org/drawingml/2006/diagram}relIds") is not None:
            info["kind"] = "smartart"
        else:
            info["kind"] = "object"
    elif tag == "grpSp":
        info["kind"] = "group"
        info["shapes"] = [shape_info(c) for c in sp if etree.QName(c).localname in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp")]
    elif tag == "cxnSp":
        info["kind"] = "connector"
    return info


def cmd_dump(path, as_json):
    with zipfile.ZipFile(path) as z:
        slides = []
        for i, part in enumerate(slide_parts(z), 1):
            root = etree.fromstring(z.read(part))
            rels = rels_of(z, part)
            layout = next((t for k, t in rels.values() if k == "slideLayout"), None)
            lname = ""
            if layout:
                cs = etree.fromstring(z.read(layout)).find(p("cSld"))
                lname = cs.get("name", "") if cs is not None else ""
            tree = root.find(p("cSld") + "/" + p("spTree"))
            shapes = [shape_info(c) for c in tree if etree.QName(c).localname in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp")]
            title = next((s.get("text", "") for s in shapes if s.get("placeholder") in ("title", "ctrTitle")), "")
            notes = ""
            npart = next((t for k, t in rels.values() if k == "notesSlide"), None)
            if npart:
                nroot = etree.fromstring(z.read(npart))
                for sp in nroot.iter(p("sp")):
                    ph = sp.find(".//" + p("ph"))
                    if ph is not None and ph.get("type") == "body":
                        notes = body_text(sp.find(p("txBody")))
            trans = root.find(p("transition")) is not None or root.find(".//" + p("transition")) is not None
            anim = len(root.findall(".//" + p("par")))
            slides.append({"slide": i, "part": part, "layout": lname, "hidden": root.get("show") == "0", "title": title,
                           "shapes": shapes, "notes": notes, "transition": trans, "animated": anim > 0})
    if as_json:
        print(json.dumps({"slides": slides}, ensure_ascii=False, indent=1))
    else:
        def show(sh, ind="  "):
            k = sh.get("kind")
            tag = f"{ind}- {k}" + (f" [{sh['placeholder']}]" if sh.get("placeholder") else "") + f" {sh['name']!r}"
            if k == "text" and sh.get("text"):
                print(tag + ": " + sh["text"].replace("\n", " ⏎ ")[:300])
            elif k == "table":
                print(tag + ":")
                for row in sh["rows"]:
                    print(ind + "    | " + " | ".join(c.replace("\n", " ") for c in row) + " |")
            elif k == "group":
                print(tag)
                for c in sh["shapes"]:
                    show(c, ind + "    ")
            elif k != "text":
                print(tag + (f" alt={sh['alt']!r}" if sh.get("alt") else ""))
        for s in slides:
            flags = " ".join(x for x, on in (("hidden", s["hidden"]), ("transition", s["transition"]), ("animations", s["animated"])) if on)
            print(f"\n## Slide {s['slide']} ({s['layout']}){' [' + flags + ']' if flags else ''}: {s['title']}")
            for sh in s["shapes"]:
                if sh.get("placeholder") in ("title", "ctrTitle"):
                    continue
                show(sh)
            if s["notes"]:
                print("  notes: " + s["notes"].replace("\n", " ⏎ ")[:500])
    done(True, slides=len(slides))


TOKEN_RX = re.compile(r"\d+(?:[.,'\u00a0\u202f]\d+)*|\w+|\s+|[^\w\s]")


def trim_common(old, new):
    """Common leading/trailing whole tokens (numbers kept whole) -> (prefix_len, suffix_len)."""
    a, b = TOKEN_RX.findall(old), TOKEN_RX.findall(new)
    i = 0
    while i < min(len(a), len(b)) and a[i] == b[i]:
        i += 1
    j = 0
    while j < min(len(a), len(b)) - i and a[-1 - j] == b[-1 - j]:
        j += 1
    pre = len("".join(a[:i]))
    suf = len("".join(a[len(a) - j:])) if j else 0
    return pre, suf


def replace_in_para(par, needle, repl):
    """Replace every occurrence of needle in a paragraph's runs (fields untouched). Only the
    tokens that differ are rewritten, so the runs around them keep their own format; new text
    takes the format of the run where the change starts."""
    n, start = 0, 0
    pre, suf = trim_common(needle, repl)
    mid = repl[pre:len(repl) - suf]
    while True:
        segs, pos = [], 0
        for r in [r for r in par if r.tag == a("r")]:
            t = r.find(a("t"))
            txt = (t.text or "") if t is not None else ""
            segs.append((r, t, pos, pos + len(txt)))
            pos += len(txt)
        text = "".join((t.text or "") if t is not None else "" for _, t, _, _ in segs)
        k = text.find(needle, start) if needle else -1
        if k < 0:
            return n
        i, j = k + pre, k + len(needle) - suf
        if i == j:   # pure insertion: into the run that ends there (else the one that starts there)
            seg = next((sg for sg in segs if sg[1] is not None and sg[2] < i <= sg[3]), None) \
                or next(sg for sg in segs if sg[1] is not None and sg[2] <= i <= sg[3])
            r, t, s0, _ = seg
            t.text = (t.text or "")[:i - s0] + mid + (t.text or "")[i - s0:]
            touched = [seg]
        else:
            touched, first = [], True
            for sg in segs:
                r, t, s0, s1 = sg
                if t is None or s1 <= i or s0 >= j:
                    continue
                txt = t.text or ""
                a0, a1 = max(i, s0) - s0, min(j, s1) - s0
                t.text = txt[:a0] + (mid if first else "") + txt[a1:]
                first = False
                touched.append(sg)
        for r, t, s0, s1 in touched:
            if t.text != t.text.strip():
                t.set(f"{{{XML_NS}}}space", "preserve")
        # drop runs left empty by the replacement (never the first one touched)
        for r, t, s0, s1 in touched[1:]:
            if not t.text and r.getparent() is not None:
                par.remove(r)
        n += 1
        start = k + len(repl)


def cmd_edit(path, edits_path, out):
    if Path(out).resolve() == Path(path).resolve():
        done(False, error="OUT must be a new file; never write over the input")
    edits = json.loads(Path(edits_path).read_text(encoding="utf-8"))
    if not isinstance(edits, list):
        done(False, error="EDITS.json must be a list")
    changed, report = {}, []
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        sl = slide_parts(z)
        for k, ed in enumerate(edits):
            needle, repl = ed.get("find", ""), ed.get("replace")
            if not needle or repl is None:
                report.append({"edit": k, "status": "invalid"}); continue
            targets = []
            for i, part in enumerate(sl, 1):
                if ed.get("slides") and i not in ed["slides"]:
                    continue
                targets.append(part)
                if ed.get("notes", True):
                    targets += [t for kind, t in rels_of(z, part).values() if kind == "notesSlide"]
            if ed.get("where") == "all":
                targets += [n for n in names if re.match(r"ppt/(slideLayouts|slideMasters)/[^/]+\.xml$", n)]
            count = 0
            for part in targets:
                root = changed.get(part)
                if root is None:
                    root = etree.fromstring(z.read(part))
                c = sum(replace_in_para(par, needle, repl) for par in list(root.iter(a("p"))))
                if c:
                    changed[part] = root
                    count += c
            if not count:
                # look in the parts as already edited: text an earlier edit replaced is not "split"
                cur = lambda t: etree.tostring(changed[t], encoding="unicode") if t in changed else z.read(t).decode("utf-8", "replace")
                raw = any(needle in cur(t) for t in targets)
                before = any(needle in z.read(t).decode("utf-8", "replace") for t in targets if t in changed)
                status = "in_field_or_split" if raw else "already_replaced" if before else "not_found"
                report.append({"edit": k, "find": needle, "status": status})
            else:
                report.append({"edit": k, "find": needle, "status": "applied", "count": count})
        tmp = Path(out).with_name(Path(out).name + ".part")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
            for it in z.infolist():
                if it.filename in changed:
                    zo.writestr(it, etree.tostring(changed[it.filename], xml_declaration=True, encoding="UTF-8", standalone=True))
                else:
                    zo.writestr(it, z.read(it.filename))
        tmp.replace(out)
    bad = [r for r in report if r["status"] not in ("applied", "already_replaced")]
    print(json.dumps(report, ensure_ascii=False, indent=1), file=sys.stderr)
    done(not bad, output=str(out), applied=sum(r.get("count", 0) for r in report), problems=bad)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    d = sub.add_parser("dump"); d.add_argument("file"); d.add_argument("--json", action="store_true")
    e = sub.add_parser("edit"); e.add_argument("file"); e.add_argument("edits"); e.add_argument("-o", "--output", required=True)
    x = ap.parse_args()
    if not zipfile.is_zipfile(x.file):
        done(False, error="not a .pptx (zip) file", file=x.file)
    if x.cmd == "dump":
        cmd_dump(x.file, x.json)
    else:
        cmd_edit(x.file, x.edits, x.output)


if __name__ == "__main__":
    main()
