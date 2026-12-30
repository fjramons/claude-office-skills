# /// script
# requires-python = ">=3.10"
# dependencies = ["pillow>=10"]
# ///
"""pdf_ops - everyday PDF work with PdfCraft (headless), checked with poppler.

Every command that changes a PDF works on a staged copy and writes a NEW file (-o OUT, which must
not exist); the input is never touched. Page lists are 1-based: "1-3,6,9-".

  info FILE [--json]              pages, size, metadata, encryption, form fields, scanned pages
  merge -o OUT FILE[#PAGES] ...   join PDFs (also images, .txt) in order; FILE#2-4 takes some pages;
                                  a single image or .txt is converted to PDF
  pages FILE -o OUT [--keep P] [--delete P] [--order P] [--rotate P=DEG ...]
  split FILE OUTDIR [--every N | --before P | --bookmarks | --ranges P P ... | --size-mb X]
  form FILE                       the fillable fields: name, type, value, options, page
  fill FILE DATA.json -o OUT [--flatten]
                                  DATA.json maps field name -> text / true|false / option / [options]
  place FILE ITEMS.json -o OUT    write on a form WITHOUT fields (Fill & Sign), baked into the page:
        [{"page": 1, "at": [x, y], "text": "Jane Doe"},             points from the top-left
         {"after": "Name:", "text": "Jane Doe"},                     right of a label found on the page
         {"after": "Date:", "type": "date", "format": "dd/mm/yyyy"},
         {"page": 2, "at": [350, 700], "type": "signature", "image": "sign.png", "width": 160},
         {"page": 1, "box": [60, 380, 280, 460], "type": "signature", "image": "sign.png"},  fit in a box
                                                                  (a signature may use "text" instead)
         {"after": "I agree", "type": "check"}]                  check / cross / dot
        optional "font_size", "dx", "dy" (offset from the label, points), "nth" (which match, 1-based)
  redact FILE -o OUT [--preset NAME ...] [--find TEXT ...] [--regex RX ...] [--dry-run] [--keep-hidden]
        presets: email phone-es dni nie cif iban card nss. Removes the text for good, then removes
        hidden data (metadata, hidden text and layers, private data) and verifies the result:
        nothing that matched may still be extractable. --dry-run only counts the matches.
  audit FILE                      read-only: fake redactions (black boxes over text that can still be
                                  copied, marks never applied) and hidden data (metadata, layers...)
  ocr FILE -o OUT [--lang spa+eng] [--force]
        make scanned pages searchable: ocrmypdf + tesseract when installed (any language),
        otherwise PdfCraft's built-in reader (English only).
  extract FILE -o OUT.md [--pages P] [--tables] [--careful]
        read a scan or a PHOTO (PDF, JPEG, PNG...) into Markdown with a vision model that runs on this
        computer (llama.cpp + the model named in PDF_OCR_MODEL / PDF_OCR_MMPROJ; optional).
        --tables reads the tables a second time, by cells, and lists the figures on which both
        readings disagree. --careful uses the second model, PDF_OCR_CAREFUL_MODEL (slower).
  compress FILE -o OUT [--mobile]
  pdfa FILE -o OUT [--level 2b|3b]
  number FILE -o OUT [--format "<<1>> / <<n>>"] [--where footer_center] [--skip-first] [--start N]
  watermark FILE -o OUT TEXT [--opacity 0.15] [--pages P]
  export FILE -o OUT.docx|.pptx|.md|.html|.rtf|.txt
  preview FILE P.png [--pages N] [--first N]   stacked render of some pages, to look at
  protect FILE -o OUT / unlock FILE -o OUT
        ask for the password on the terminal (never on the command line): the USER runs these in
        their own terminal; they refuse to run without one.

Last line: RESULT_OK {json} or RESULT_ERROR {json}. Exit 0 ok, 1 error, 2 usage, 5 PdfCraft missing.
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
PLUGIN = HERE.parents[2]
sys.path.insert(0, str(PLUGIN / "scripts" / "lib"))
sys.dont_write_bytecode = True

# name: (PdfCraft redact_mark arguments, Python regex used to verify the result, or None)
PRESETS = {
    "email": ({"pattern": "email"}, r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+"),
    "phone-es": ({"regex": r"(?:\+34[ .-]?)?\b[6789](?:[ .-]?\d){8}\b"}, r"(?:\+34[ .-]?)?\b[6789](?:[ .-]?\d){8}\b"),
    "dni": ({"regex": r"\b\d{8}[ -]?[A-Za-z]\b"}, r"\b\d{8}[ -]?[A-Za-z]\b"),
    "nie": ({"regex": r"\b[XYZxyz][ -]?\d{7}[ -]?[A-Za-z]\b"}, r"\b[XYZxyz][ -]?\d{7}[ -]?[A-Za-z]\b"),
    "cif": ({"regex": r"\b[ABCDEFGHJNPQRSUVW]-?\d{7}[0-9A-J]\b"}, r"\b[ABCDEFGHJNPQRSUVW]-?\d{7}[0-9A-J]\b"),
    "iban": (None, None),   # see IBAN_RX: one expression per length, each checksum-validated
    "card": ({"pattern": "credit-card"}, r"\b(?:\d[ -]?){13,19}\b"),
    "nss": ({"regex": r"\b\d{2}[ /-]?\d{8}[ /-]?\d{2}\b"}, r"\b\d{2}[ /-]?\d{8}[ /-]?\d{2}\b"),
}
# A greedy expression would run into the next word ("... 5766 2.") and fail the checksum, so
# every IBAN length (4 + 4n [+ 1-3] characters) gets its own expression; wrong ones never validate.
IBAN_RX = [rf"\b[A-Z]{{2}}\d{{2}}(?:[ -]?[A-Z0-9]{{4}}){{{n}}}{tail}\b"
           for n in range(2, 8) for tail in ("", "[ -]?[A-Z0-9]{1,3}")]
HIDDEN = ("metadata", "hidden-text", "hidden-layers", "private-data")


def done(ok, **kw):
    print(("RESULT_OK " if ok else "RESULT_ERROR ") + json.dumps(kw, ensure_ascii=False, default=str))
    sys.exit(0 if ok else 1)


def run(argv, timeout=600):
    return subprocess.run(argv, capture_output=True, text=True, timeout=timeout)


def page_list(spec, n):
    """'1-3,6,9-' -> [1, 2, 3, 6, 9, ..., n] (order kept, as written)."""
    out = []
    for part in str(spec).replace(" ", "").split(","):
        if not part:
            continue
        m = re.fullmatch(r"(\d*)-(\d*)|(\d+)", part)
        if not m:
            raise ValueError(f"bad page list: {spec!r}")
        if m.group(3):
            a = b = int(m.group(3))
        else:
            a, b = int(m.group(1) or 1), int(m.group(2) or n)
        step = 1 if b >= a else -1
        out += list(range(a, b + step, step))
    bad = [p for p in out if p < 1 or p > n]
    if bad:
        raise ValueError(f"pages out of range 1-{n}: {bad[:5]}")
    return out


def mask(s):
    s = s.strip()
    return s[:2] + "*" * max(len(s) - 4, 1) + s[-2:] if len(s) > 4 else "*" * len(s)


# ---------------------------------------------------------------- poppler (read-only)

def pdfinfo(path):
    r = run(["pdfinfo", str(path)], 60)
    info = {}
    for line in r.stdout.splitlines():
        if ":" in line:
            k, v = line.split(":", 1)
            info[k.strip()] = v.strip()
    if r.returncode and "Incorrect password" in r.stderr:
        info["Encrypted"] = "yes (needs a password to open)"
    return info


def page_count(path):
    try:
        return int(pdfinfo(path).get("Pages", "0"))
    except ValueError:
        return 0


def page_texts(path):
    r = run(["pdftotext", "-enc", "UTF-8", str(path), "-"], 300)
    return r.stdout.split("\f")[:-1] if r.stdout else []


def flat(s):
    return re.sub(r"\s+", " ", s)


def encrypted(path):
    return pdfinfo(path).get("Encrypted", "no").startswith("yes")


# ---------------------------------------------------------------- PdfCraft on a staged copy

class Stage:
    """A folder PdfCraft may read and write, with copies of the inputs. Removed on exit."""

    def __init__(self, tag):
        import officeconfig as oc
        work = Path(os.path.expanduser(oc.get("OFFICE_WORK_DIR", "~/.local/share/claude-office-skills/work")))
        work.mkdir(parents=True, exist_ok=True)
        self.dir = Path(tempfile.mkdtemp(prefix=f"pdf-{tag}-", dir=work))
        self.app = None

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        if self.app:
            self.app.close()
        shutil.rmtree(self.dir, ignore_errors=True)

    def copy(self, src, name=None):
        dst = self.dir / (name or Path(src).name)
        shutil.copyfile(src, dst)
        return dst

    def pc(self):
        if not self.app:
            from mcpclient import App
            self.app = App("pdfcraft", self.dir, client="pdf_ops")
        return self.app

    def call(self, tool, **args):
        """Any PdfCraft tool: the core ones directly, the rest through tool_call."""
        core = {"doc_open", "doc_info", "doc_save", "doc_close", "page_render", "text_extract", "text_find",
                "doc_combine", "doc_split", "edit_undo"}
        g = self.pc()
        return g.tool(tool, **args) if tool in core else g.tool("tool_call", name=tool, arguments=args)

    def open(self, path):
        return self.call("doc_open", path=str(path))["doc"]

    def save(self, doc, name="out.pdf", **kw):
        out = self.dir / name
        self.call("doc_save", doc=doc, path=str(out), **kw)
        return out


def new_output(out, inputs=()):
    out = Path(out)
    if out.exists():
        done(False, error=f"{out} already exists; choose a new name (the user's files are never overwritten)")
    for i in inputs:
        if out.resolve() == Path(i).resolve():
            done(False, error="OUT must be a new file, not the input")
    out.parent.mkdir(parents=True, exist_ok=True)
    return out


def deliver(tmp, out):
    shutil.move(str(tmp), str(out))
    return str(out)


def need_plain(path):
    if not Path(path).exists():
        done(False, error=f"no such file: {path}")
    if encrypted(path):
        done(False, error="the PDF is password-protected: ask the user to run `pdf_ops.py unlock` in their own "
                          "terminal (they type the password there), then work on the unlocked copy", file=str(path))


# ---------------------------------------------------------------- commands

def cmd_info(path, as_json):
    if not Path(path).exists():
        done(False, error=f"no such file: {path}")
    info = pdfinfo(path)
    rep = {"file": str(path), "pages": int(info.get("Pages", 0) or 0), "bytes": Path(path).stat().st_size,
           "page_size": info.get("Page size", ""), "encrypted": info.get("Encrypted", "no"),
           "title": info.get("Title", ""), "author": info.get("Author", ""), "creator": info.get("Creator", ""),
           "producer": info.get("Producer", ""), "pdf_version": info.get("PDF version", ""),
           "tagged": info.get("Tagged", ""), "form": info.get("Form", "none"), "javascript": info.get("JavaScript", "")}
    if not rep["encrypted"].startswith("yes"):
        texts = page_texts(path)
        rep["scanned_pages"] = [i + 1 for i, t in enumerate(texts) if len(t.strip()) < 20]
        rep["text_chars"] = sum(len(t) for t in texts)
        if rep["scanned_pages"]:
            rep["hint"] = "pages without text are probably scans: `ocr` makes them searchable"
    if as_json:
        print(json.dumps(rep, ensure_ascii=False, indent=1))
    done(True, **({} if as_json else rep))


def cmd_merge(out, items, conflicts):
    paths, pages = [], []
    for it in items:
        f, _, rng = it.partition("#") if not Path(it).exists() else (it, "", "")
        if not Path(f).exists():
            done(False, error=f"no such file: {f}")
        if f.lower().endswith(".pdf"):
            need_plain(f)
        paths.append(f)
        pages.append(rng or None)
    if len(paths) < 2 and paths[0].lower().endswith(".pdf"):
        done(False, error="merge needs at least two inputs (or one image or .txt to convert); "
                          "to take some pages of one PDF use `pages --keep`")
    out = new_output(out, paths)
    with Stage("merge") as st:
        staged = [st.copy(p, f"{k:02d}-{Path(p).name}") for k, p in enumerate(paths, 1)]
        tmp = st.dir / "merged.pdf"
        single = len(staged) == 1   # PdfCraft only combines two or more: convert it twice, keep the first
        if single:
            staged, pages = staged * 2, pages * 2
        r = st.call("doc_combine", paths=[str(p) for p in staged], pages=pages, out=str(tmp), field_conflicts=conflicts)
        if single:
            half = st.dir / "single.pdf"
            st.call("page_extract", doc=st.open(tmp), pages=list(range(1, page_count(tmp) // 2 + 1)), out=str(half))
            tmp = half
        res = deliver(tmp, out)
    done(True, output=res, pages=page_count(res), inputs=len(paths), renamed_fields=r.get("renamed_fields", []))


def cmd_pages(path, out, keep, delete, order, rotate):
    need_plain(path)
    out = new_output(out, [path])
    n = page_count(path)
    try:
        sel = list(range(1, n + 1))
        if keep:
            sel = [p for p in page_list(keep, n)]
        if delete:
            gone = set(page_list(delete, n))
            sel = [p for p in sel if p not in gone]
        if order:
            sel = page_list(order, n)
        rot = []
        for r in rotate or []:
            spec, _, deg = r.partition("=")
            deg = int(deg or 90)
            if deg % 90:
                raise ValueError("rotation must be a multiple of 90")
            rot.append((page_list(spec, n), deg))
    except ValueError as e:
        done(False, error=str(e))
    if not sel:
        done(False, error="no pages left")
    with Stage("pages") as st:
        doc = st.open(st.copy(path, "in.pdf"))
        if sel != list(range(1, n + 1)):
            tmp = st.dir / "sel.pdf"
            st.call("page_extract", doc=doc, pages=sel, out=str(tmp))
            doc = st.open(tmp)
        for pages, deg in rot:   # rotation page numbers refer to the ORIGINAL pages
            mapped = [sel.index(p) + 1 for p in pages if p in sel]
            if mapped:
                st.call("page_rotate", doc=doc, pages=mapped, degrees=deg)
        res = deliver(st.save(doc), out)
    done(True, output=res, pages=page_count(res), order=sel if len(sel) <= 60 else f"{len(sel)} pages")


def cmd_split(path, outdir, every, before, bookmarks, ranges, size_mb):
    need_plain(path)
    outdir = Path(outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    n = page_count(path)
    stem = Path(path).stem
    with Stage("split") as st:
        src = st.copy(path, Path(path).name)
        doc = st.open(src)
        parts = st.dir / "parts"
        parts.mkdir()
        if ranges:
            for k, rng in enumerate(ranges, 1):
                try:
                    pl = page_list(rng, n)
                except ValueError as e:
                    done(False, error=str(e))
                st.call("page_extract", doc=doc, pages=pl, out=str(parts / f"{stem}-part{k}.pdf"))
        else:
            args = {"doc": doc, "out_dir": str(parts)}
            if every:
                args["every"] = every
            elif before:
                args["before"] = page_list(before, n)
            elif bookmarks:
                args["bookmarks"] = True
            elif size_mb:
                args["max_mb"] = size_mb
            else:
                done(False, error="say how to split: --every, --before, --bookmarks, --ranges or --size-mb")
            st.call("doc_split", **args)
        made = sorted(parts.glob("*.pdf"), key=lambda p: [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", p.name)])
        clash = [p.name for p in made if (outdir / p.name).exists()]
        if clash:
            done(False, error="files with these names already exist in OUTDIR; choose another folder", files=clash[:10])
        res = [{"file": deliver(p, outdir / p.name), "pages": None} for p in made]
    for r in res:
        r["pages"] = page_count(r["file"])
    done(True, outdir=str(outdir), parts=res)


def fields_of(st, doc):
    fs = st.call("form_fields", doc=doc).get("fields", [])
    keep = ("name", "type", "value", "options", "page", "required", "read_only", "export_values", "multiline", "max_length")
    out = []
    for f in fs:
        g = {k: f[k] for k in keep if k in f and f[k] not in (None, False, [])}
        if isinstance(g.get("options"), list):
            g["options"] = [o.get("value", o) if isinstance(o, dict) else o for o in g["options"]]
        out.append(g)
    return out


def cmd_form(path):
    need_plain(path)
    with Stage("form") as st:
        fields = fields_of(st, st.open(st.copy(path, "in.pdf")))
    hint = None if fields else ("no fillable fields: write on it with `place` (text, dates, checks, signature "
                                "at a label or at coordinates); `preview` shows where")
    done(True, file=str(path), count=len(fields), fields=fields, **({"hint": hint} if hint else {}))


def cmd_fill(path, data_path, out, flatten):
    need_plain(path)
    out = new_output(out, [path])
    values = json.loads(Path(data_path).read_text(encoding="utf-8"))
    if not isinstance(values, dict):
        done(False, error="DATA.json must be an object: field name -> value")
    with Stage("fill") as st:
        doc = st.open(st.copy(path, "in.pdf"))
        fields = {f["name"]: f for f in fields_of(st, doc)}
        unknown = [k for k in values if k not in fields]
        if unknown:
            done(False, error="unknown fields", unknown=unknown, available=list(fields)[:200])
        bad = []
        for k, v in values.items():
            f = fields[k]
            if f.get("read_only"):
                bad.append(f"{k}: read-only")
            opts = f.get("options")
            if opts and isinstance(v, str) and v not in opts and f.get("type") in ("radio", "list", "combo") \
                    and not f.get("editable"):
                bad.append(f"{k}: {v!r} is not one of {opts}")
        if bad:
            done(False, error="values that cannot be set", problems=bad)
        st.call("form_fill", doc=doc, values=values)
        if flatten:
            st.call("doc_flatten", doc=doc, fields=True, comments=False)
        tmp = st.save(doc)
        # read back
        doc2 = st.open(tmp)
        after = {f["name"]: f.get("value") for f in fields_of(st, doc2)} if not flatten else {}
        res = deliver(tmp, out)
    missing_req = [n for n, f in fields.items() if f.get("required") and n not in values and not f.get("value")]
    text = flat(" ".join(page_texts(res)))
    unseen = [k for k, v in values.items() if isinstance(v, str) and v and flatten and flat(v) not in text]
    mismatch = [k for k, v in values.items() if not flatten and isinstance(v, (str, bool)) and
                str(after.get(k)).lower() not in (str(v).lower(), "on" if v is True else "\0", "yes" if v is True else "\0")
                and not (v is False and after.get(k) in (False, None, "Off"))]
    warnings = []
    if missing_req:
        warnings.append(f"required fields left empty: {missing_req}")
    if unseen:
        warnings.append(f"flattened values not found in the page text: {unseen}")
    if mismatch:
        warnings.append(f"read back differs for: {mismatch}")
    done(not unseen, output=res, filled=len(values), flattened=flatten, warnings=warnings)


def cmd_place(path, items_path, out):
    need_plain(path)
    out = new_output(out, [path])
    items = json.loads(Path(items_path).read_text(encoding="utf-8"))
    if not isinstance(items, list):
        done(False, error="ITEMS.json must be a list")
    placed = []
    with Stage("place") as st:
        doc = st.open(st.copy(path, "in.pdf"))
        for k, it in enumerate(items):
            kind = it.get("type", "text")
            args = {"doc": doc, "type": kind}
            if "after" in it:
                hits = st.call("text_find", doc=doc, query=it["after"]).get("matches", [])
                if it.get("page"):
                    hits = [h for h in hits if h["page"] == it["page"]]
                nth = int(it.get("nth", 1))
                if len(hits) < nth:
                    done(False, error=f"item {k}: label {it['after']!r} not found" + (f" on page {it['page']}" if it.get("page") else ""),
                         placed=placed)
                h = hits[nth - 1]
                x0, y0, x1, y1 = h["rects"][-1]
                args["page"] = h["page"]
                args["at"] = [x1 + float(it.get("dx", 6)), y0 + float(it.get("dy", 0))]
            elif "box" in it and "page" in it:
                args["page"], args["at"] = int(it["page"]), [float(v) for v in it["box"][:2]]
            elif "at" in it and "page" in it:
                args["page"], args["at"] = int(it["page"]), [float(v) for v in it["at"]]
            else:
                done(False, error=f"item {k}: needs page+at or after", placed=placed)
            if kind in ("signature", "initials") and it.get("image"):
                img = st.copy(it["image"], f"sig-{k}{Path(it['image']).suffix}")
                rect = image_rect(img, args["at"], it)
                st.call("page_add_image", doc=doc, page=args["page"], path=str(img), rect=rect)
                placed.append({"item": k, "type": kind, "page": args["page"], "rect": [round(v, 1) for v in rect]})
                continue
            if kind == "signature" or kind == "initials":
                if it.get("text"):
                    args["text"] = it["text"]
                else:
                    done(False, error=f"item {k}: a signature needs image or text")
            elif kind in ("text",):
                args["text"] = str(it.get("text", ""))
            elif kind == "date" and it.get("format"):
                args["format"] = it["format"]
            for opt in ("font_size", "color"):
                if opt in it:
                    args[opt] = it[opt]
            st.call("fill_sign_add", **args)
            placed.append({"item": k, "type": kind, "page": args["page"], "at": [round(v, 1) for v in args["at"]]})
        res = deliver(st.save(doc, flatten_fill_sign=True), out)
    done(True, output=res, placed=placed, hint="look at the result with `preview` before handing it over")


def image_rect(img, at, it):
    """[x0, y0, x1, y1] from the top-left: `box` fits the image inside it (centred), otherwise
    `width` (default 150 pt) from `at`, keeping the image's proportions."""
    from PIL import Image
    w, h = Image.open(img).size
    if it.get("box"):
        x0, y0, x1, y1 = [float(v) for v in it["box"]]
        s = min((x1 - x0) / w, (y1 - y0) / h)
        cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
        return [cx - w * s / 2, cy - h * s / 2, cx + w * s / 2, cy + h * s / 2]
    width = float(it.get("width", 150))
    x, y = at
    return [x, y, x + width, y + width * h / w]


def find_terms(texts, presets, finds, regexes):
    """What the requested patterns match in the text, per term: {term: set(strings)}."""
    full = flat(" ".join(texts))
    hits = {}
    for p in presets:
        if p == "iban":
            hits[p] = {m.group(1) for rx in IBAN_RX for m in re.finditer(f"(?=({rx}))", full) if iban_ok(m.group(1))}
            continue
        rx = PRESETS[p][1]
        hits[p] = {m.group(0) for m in re.finditer(rx, full)}
        if p == "dni":
            hits[p] = {h for h in hits[p] if dni_ok(h)}
    for f in finds:
        hits["find:" + f] = {m.group(0) for m in re.finditer(re.escape(f), full, re.I)}
    for r in regexes:
        try:
            hits["regex:" + r] = {m.group(0) for m in re.finditer(r, full)}
        except re.error:
            hits["regex:" + r] = None   # Rust-only syntax: cannot verify by text
    return hits


def iban_ok(s):
    s = re.sub(r"[ -]", "", s).upper()
    if len(s) < 15:
        return False
    n = "".join(str(int(c, 36)) for c in s[4:] + s[:4])
    return int(n) % 97 == 1


def dni_ok(s):
    s = re.sub(r"[ -]", "", s).upper()
    return "TRWAGMYFPDXBNJZSQVHLCKE"[int(s[:8]) % 23] == s[8]


def cmd_redact(path, out, presets, finds, regexes, dry, keep_hidden):
    need_plain(path)
    if not (presets or finds or regexes):
        done(False, error="say what to redact: --preset, --find or --regex", presets=list(PRESETS))
    bad = [p for p in presets if p not in PRESETS]
    if bad:
        done(False, error=f"unknown presets {bad}", presets=list(PRESETS))
    if not dry:
        out = new_output(out, [path])
    before = find_terms(page_texts(path), presets, finds, regexes)
    marks, notes = {}, []
    with Stage("redact") as st:
        doc = st.open(st.copy(path, "in.pdf"))

        def mark(term, **args):
            try:
                r = st.call("redact_mark", doc=doc, **args)
                marks[term] = r.get("marked", 0)
            except RuntimeError as e:
                if "nothing matched" in str(e):
                    marks[term] = 0
                else:
                    raise
        for p in presets:
            if p == "iban":
                n = 0
                for rx in IBAN_RX:
                    mark("iban", regex=rx, validate="iban"); n += marks["iban"]
                marks["iban"] = n
            else:
                mark(p, **PRESETS[p][0])
        for f in finds:
            mark("find:" + f, find=f)
        for r in regexes:
            mark("regex:" + r, regex=r)
        summary = {t: {"marked": marks.get(t, 0),
                       "distinct_in_text": None if before[t] is None else len(before[t]),
                       "examples": None if before[t] is None else [mask(x) for x in sorted(before[t])[:3]]}
                   for t in before}
        if dry:
            done(True, dry_run=True, terms=summary, total_marked=sum(marks.values()))
        if not sum(marks.values()):
            done(False, error="nothing matched; nothing was written", terms=summary)
        applied = st.call("redact_apply", doc=doc)
        hidden = {}
        if not keep_hidden:
            info = st.call("doc_hidden_info", doc=doc)
            cats = [c["category"] for c in info.get("categories", []) if c["category"] in HIDDEN and c.get("count")]
            if cats:
                st.call("doc_remove_hidden", doc=doc, categories=cats)
                hidden = {c["category"]: c["count"] for c in info["categories"] if c["category"] in cats}
        tmp = st.save(doc, full=True)
        doc2 = st.open(tmp)
        audit = st.call("doc_audit_redactions", doc=doc2)
        res = deliver(tmp, out)
    after_text = flat(" ".join(page_texts(res)))
    squeezed = re.sub(r"[\s-]", "", after_text).lower()
    left = {}
    for t, found in before.items():
        if found is None:
            notes.append(f"{t}: not Python regex syntax, so not verified against the text; check the preview")
            continue
        rest = [x for x in found if x in after_text or re.sub(r"[\s-]", "", x).lower() in squeezed]
        if rest:
            left[t] = [mask(x) for x in rest[:5]]
    for t, s in summary.items():
        if s["distinct_in_text"] and s["marked"] < s["distinct_in_text"]:
            notes.append(f"{t}: {s['found_in_text']} distinct matches in the text but {s['marked']} marks")
    ok = not left and not audit.get("count")
    done(ok, output=res, terms=summary, applied=applied.get("applied"), still_holding=applied.get("still_holding"),
         hidden_removed=hidden, still_readable=left, audit_findings=audit.get("findings", [])[:10], notes=notes,
         **({} if ok else {"error": "some redacted text can still be read; do not hand this file over"}))


def cmd_audit(path):
    """Read-only: fake redactions (covered but extractable text, unapplied marks) and hidden data."""
    need_plain(path)
    with Stage("audit") as st:
        doc = st.open(st.copy(path, "in.pdf"))
        audit = st.call("doc_audit_redactions", doc=doc)
        hidden = st.call("doc_hidden_info", doc=doc)
    cats = {c["category"]: c["count"] for c in hidden.get("categories", []) if c.get("count")}
    findings = audit.get("findings", [])
    done(True, file=str(path), fake_redactions=len(findings),
         findings=[{k: f.get(k) for k in ("page", "kind", "text") if k in f} for f in findings[:20]],
         hidden_data=cats, safe=not findings,
         **({"hint": "the covered text can still be copied: redact it for real with `redact --find`"} if findings else {}))


def tesseract_langs():
    if not shutil.which("tesseract"):
        return []
    r = run(["tesseract", "--list-langs"], 30)
    return [x.strip() for x in (r.stdout + r.stderr).splitlines()[1:] if x.strip() and " " not in x.strip()]


def default_lang():
    loc = os.environ.get("LC_ALL") or os.environ.get("LC_MESSAGES") or os.environ.get("LANG") or ""
    iso = {"es": "spa", "en": "eng", "fr": "fra", "de": "deu", "it": "ita", "pt": "por", "ca": "cat"}
    lang = iso.get(loc[:2].lower(), "eng")
    return lang if lang == "eng" else lang + "+eng"


def cmd_ocr(path, out, lang, force):
    need_plain(path)
    out = new_output(out, [path])
    lang = lang or default_lang()
    have = tesseract_langs()
    if shutil.which("ocrmypdf") and have:
        miss = [l for l in lang.split("+") if l not in have]
        if miss:
            done(False, error=f"tesseract has no data for {miss}", installed=have,
                 hint="Debian/Ubuntu/Mint: sudo apt install " + " ".join(f"tesseract-ocr-{m}" for m in miss))
        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td) / "ocr.pdf"
            argv = ["ocrmypdf", "-l", lang, "--rotate-pages", "--deskew", "--output-type", "pdf",
                    "--force-ocr" if force else "--skip-text", str(path), str(tmp)]
            r = run(argv, 3600)
            if r.returncode not in (0, 10) or not tmp.exists():   # 10: PDF/A conversion warning only
                done(False, error="ocrmypdf failed", detail=(r.stderr or r.stdout).strip()[-600:])
            res = deliver(tmp, out)
        engine = "ocrmypdf+tesseract"
    else:
        if not lang.startswith("eng") or "+" in lang and set(lang.split("+")) != {"eng"}:
            if lang.split("+")[0] != "eng":
                done(False, error=f"no OCR engine for {lang}: PdfCraft's built-in reader knows English only",
                     hint="install ocrmypdf and the tesseract language (Debian/Ubuntu/Mint: "
                          "sudo apt install ocrmypdf tesseract-ocr-spa), or pass --lang eng")
        with Stage("ocr") as st:
            doc = st.open(st.copy(path, "in.pdf"))
            args = {"doc": doc, "language": "en", "auto_rotate": True, "deskew": True}
            if force:
                args["force_ocr"] = True
            r = st.call("ocr_recognize", **args)
            res = deliver(st.save(doc, full=True), out)
        engine = "pdfcraft-ocrs"
    texts = page_texts(res)
    empty = [i + 1 for i, t in enumerate(texts) if len(t.strip()) < 20]
    done(True, output=res, engine=engine, lang=lang, pages=len(texts), pages_still_without_text=empty,
         chars=sum(len(t) for t in texts))


def cmd_extract(path, out, pages, tables, careful):
    import local_ocr as lo
    need_plain(path)
    out = new_output(out, [path])
    cfg, why = lo.config(careful)
    if not cfg:
        done(False, error=why, hint="`extract` is optional. Without it: `ocr` (tesseract) for scans, or look at the "
                                    "page image yourself. Do not download a model unless the user asks for it")
    with tempfile.TemporaryDirectory() as td:
        if Path(path).read_bytes()[:5] == b"%PDF-":
            n = page_count(path)
            try:
                sel = page_list(pages, n) if pages else list(range(1, n + 1))
            except ValueError as e:
                done(False, error=str(e))
            for p in sel:
                run(["pdftoppm", "-r", "200", "-f", str(p), "-l", str(p), "-singlefile", "-png", str(path), f"{td}/{p}"])
            images = [(p, Path(td) / f"{p}.png") for p in sel]
            texts = page_texts(path)
            with_text = [p for p in sel if p <= len(texts) and len(texts[p - 1].strip()) >= 20]
        else:
            images, with_text = [(1, Path(path))], []
        parts, empty, incomplete, disagree, ntables = [], [], [], {}, 0
        t0 = time.time()
        with lo.Server(cfg) as srv:
            for p, img in images:
                try:
                    png = lo.prepare(img)
                except OSError as e:
                    raise RuntimeError(f"page {p} could not be read as an image: {e}")
                text, complete = srv.ask(png)
                if not complete or lo.looping(text):
                    incomplete.append(p)
                text = lo.inline_tables(text).strip()
                if not text:
                    empty.append(p)
                if tables:
                    ans, complete = srv.ask(png, tables=True)
                    if not complete or lo.looping(ans):
                        incomplete.append(p)
                    found = lo.html_tables(ans) if cfg["glm"] else ([ans] if "|" in ans else [])
                    ntables += len(found)
                    # every figure of the table must also be in the plain reading of the page
                    diff = lo.numbers("\n".join(found)) - lo.numbers(text)
                    if diff:
                        disagree[p] = sorted(diff)[:20]
                    text += "".join(f"\n\n<!-- page {p}, table {k} -->\n\n{t}" for k, t in enumerate(found, 1))
                parts.append((f"<!-- page {p} -->\n\n" if len(images) > 1 else "") + text)
                print(f"[pdf_ops] page {p} read ({time.time() - t0:.0f} s)", file=sys.stderr, flush=True)
        tmp = Path(td) / "out.md"
        tmp.write_text("\n\n".join(parts) + "\n", encoding="utf-8")
        res = deliver(tmp, out)
    rep = {"output": res, "engine": cfg["name"], "pages": len(images), "seconds": round(time.time() - t0),
           "pages_without_text": empty, "pages_incomplete": sorted(set(incomplete)),
           "review": "read by a language model: a wrong name or figure looks plausible; check the ones that matter "
                     "against the page"}
    if tables:
        rep.update(tables=ntables, figures_to_check=disagree)
    if with_text:
        rep["pages_with_own_text"] = with_text
        rep["hint"] = "those pages already have a text layer: `pdftotext -layout` is exact and faster if it is good"
    if len(empty) == len(images):
        done(False, error="nothing could be read", **rep)
    done(True, **rep)


def cmd_compress(path, out, mobile):
    need_plain(path)
    out = new_output(out, [path])
    size0 = Path(path).stat().st_size
    with Stage("compress") as st:
        doc = st.open(st.copy(path, "in.pdf"))
        tmp = st.dir / "small.pdf"
        if mobile:
            r = st.call("doc_optimize", doc=doc, path=str(tmp), preset="mobile")
        else:
            r = st.call("doc_reduce", doc=doc, path=str(tmp))
        if not tmp.exists():
            done(True, output=None, bytes_before=size0, note="already as small as it gets; nothing was written",
                 detail=r)
        size1 = tmp.stat().st_size
        res = deliver(tmp, out)
    done(True, output=res, bytes_before=size0, bytes_after=size1, saved=f"{100 - 100 * size1 / size0:.0f}%",
         pages=page_count(res))


def cmd_pdfa(path, out, level):
    need_plain(path)
    out = new_output(out, [path])
    notes = []
    with Stage("pdfa") as st:
        src = st.copy(path, "in.pdf")
        doc = st.open(src)
        conv = st.call("pdfa_convert", doc=doc, level=level)
        fonts = [i for i in conv.get("issues", []) if "font" in i.get("message", "").lower() and not i.get("fixable")]
        if fonts and shutil.which("gs"):
            # PdfCraft cannot embed fonts; Ghostscript's PDF/A mode can (it rewrites the file:
            # form fields and links may be flattened)
            emb = st.dir / "embedded.pdf"
            r = run(["gs", "-q", f"-dPDFA={level[0]}", "-dPDFACompatibilityPolicy=1", "-sColorConversionStrategy=RGB",
                     "-dNOPAUSE", "-dBATCH", "-sDEVICE=pdfwrite", f"-sOutputFile={emb}", str(src)], 900)
            if emb.exists() and not r.returncode:
                doc = st.open(emb)
                conv = st.call("pdfa_convert", doc=doc, level=level)
                notes.append("fonts embedded with Ghostscript first (the file was rewritten: check form fields and links)")
        tmp = st.save(doc, full=True)
        ver = st.call("pdfa_verify", doc=st.open(tmp), level=level)
        res = deliver(tmp, out)
    problems = ver.get("issues") or []
    if any("font" in i.get("message", "").lower() for i in problems) and not shutil.which("gs"):
        notes.append("fonts are not embedded and Ghostscript (gs) is not installed to embed them")
    done(not problems, output=res, level=level, compliant=not problems, issues=problems[:20], notes=notes)


def cmd_number(path, out, fmt, where, skip_first, start, size):
    need_plain(path)
    out = new_output(out, [path])
    n = page_count(path)
    with Stage("number") as st:
        doc = st.open(st.copy(path, "in.pdf"))
        args = {"doc": doc, where: fmt, "font_size": size}
        if skip_first:
            if n < 2:
                done(False, error="only one page")
            args["pages"] = list(range(2, n + 1))
            args["start_number"] = 2   # the first marked page is page 2
        if start:
            args["start_number"] = start
        st.call("doc_header_footer", **args)
        res = deliver(st.save(doc), out)
    done(True, output=res, pages=n)


def cmd_watermark(path, out, text, opacity, pages):
    need_plain(path)
    out = new_output(out, [path])
    with Stage("watermark") as st:
        doc = st.open(st.copy(path, "in.pdf"))
        args = {"doc": doc, "text": text, "opacity": opacity}
        if pages:
            args["pages"] = page_list(pages, page_count(path))
        st.call("doc_watermark", **args)
        res = deliver(st.save(doc), out)
    done(True, output=res)


def cmd_export(path, out):
    need_plain(path)
    out = new_output(out, [path])
    ext = out.suffix.lower()
    if ext == ".txt":
        r = run(["pdftotext", "-layout", "-enc", "UTF-8", str(path), str(out)], 300)
        if r.returncode:
            done(False, error=r.stderr.strip()[-300:])
        done(True, output=str(out), chars=len(out.read_text(encoding="utf-8", errors="replace")))
    if ext not in (".docx", ".pptx", ".md", ".markdown", ".html", ".rtf"):
        done(False, error="OUT must end in .docx .pptx .md .html .rtf or .txt")
    with Stage("export") as st:
        doc = st.open(st.copy(path, "in.pdf"))
        tmp = st.dir / ("out" + ext)
        st.call("doc_export_office", doc=doc, path=str(tmp))
        res = deliver(tmp, out)
    done(True, output=res, hint="a PDF has no real paragraphs or styles: check headings, tables and lists"
                                " (word skill) before handing it over")


def cmd_preview(path, png, pages, first):
    need_plain(path)
    from PIL import Image
    with tempfile.TemporaryDirectory() as td:
        last = first + pages - 1
        r = run(["pdftoppm", "-r", "60", "-png", "-f", str(first), "-l", str(last), str(path), f"{td}/p"], 300)
        imgs = [Image.open(p).convert("RGB") for p in sorted(Path(td).glob("p-*.png"))]
        if not imgs:
            done(False, error="nothing rendered", detail=r.stderr.strip()[-300:])
        w = max(i.width for i in imgs)
        sheet = Image.new("RGB", (w, sum(i.height for i in imgs) + 8 * (len(imgs) - 1)), "#888888")
        y = 0
        for i in imgs:
            sheet.paste(i, (0, y)); y += i.height + 8
        Path(png).parent.mkdir(parents=True, exist_ok=True)
        sheet.save(png)
    done(True, image=str(png), pages=len(imgs), first=first, scale="60 dpi: 1 pt = 0.83 px")


def ask_password(confirm):
    import getpass
    try:
        fd = os.open("/dev/tty", os.O_RDWR)
        ok = os.isatty(fd)
        os.close(fd)
    except OSError:
        ok = False
    if not ok:
        done(False, error="no terminal: this command asks for the password itself, so the USER must run it in "
                          "their own terminal (never pass the password through Claude)")
    pw = getpass.getpass("Password: ")
    if confirm and getpass.getpass("Repeat: ") != pw:
        done(False, error="the passwords differ")
    if not pw:
        done(False, error="empty password")
    return pw


def cmd_protect(path, out):
    need_plain(path)
    out = new_output(out, [path])
    pw = ask_password(True)
    with Stage("protect") as st:
        doc = st.open(st.copy(path, "in.pdf"))
        st.call("doc_protect", doc=doc, open_password=pw)
        res = deliver(st.save(doc, full=True), out)
    done(True, output=res, encrypted=encrypted(res))


def cmd_unlock(path, out):
    out = new_output(out, [path])
    pw = ask_password(False)
    with Stage("unlock") as st:
        src = st.copy(path, "in.pdf")
        try:
            doc = st.call("doc_open", path=str(src), password=pw)["doc"]
            st.call("doc_unprotect", doc=doc)
        except RuntimeError as e:
            done(False, error="could not open it with that password" if "password" in str(e).lower() else str(e)[:300])
        res = deliver(st.save(doc, full=True), out)
    done(True, output=res, encrypted=encrypted(res))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("info"); p.add_argument("file"); p.add_argument("--json", action="store_true")
    p = sub.add_parser("merge"); p.add_argument("-o", "--output", required=True); p.add_argument("inputs", nargs="+")
    p.add_argument("--field-conflicts", choices=("rename", "merge"), default="rename")
    p = sub.add_parser("pages"); p.add_argument("file"); p.add_argument("-o", "--output", required=True)
    p.add_argument("--keep"); p.add_argument("--delete"); p.add_argument("--order"); p.add_argument("--rotate", nargs="*")
    p = sub.add_parser("split"); p.add_argument("file"); p.add_argument("outdir")
    p.add_argument("--every", type=int); p.add_argument("--before"); p.add_argument("--bookmarks", action="store_true")
    p.add_argument("--ranges", nargs="+"); p.add_argument("--size-mb", type=float)
    p = sub.add_parser("form"); p.add_argument("file")
    p = sub.add_parser("fill"); p.add_argument("file"); p.add_argument("data"); p.add_argument("-o", "--output", required=True)
    p.add_argument("--flatten", action="store_true")
    p = sub.add_parser("place"); p.add_argument("file"); p.add_argument("items"); p.add_argument("-o", "--output", required=True)
    p = sub.add_parser("redact"); p.add_argument("file"); p.add_argument("-o", "--output")
    p.add_argument("--preset", nargs="+", action="extend", default=[]); p.add_argument("--find", nargs="+", action="extend", default=[])
    p.add_argument("--regex", nargs="+", action="extend", default=[]); p.add_argument("--dry-run", action="store_true")
    p.add_argument("--keep-hidden", action="store_true")
    p = sub.add_parser("audit"); p.add_argument("file")
    p = sub.add_parser("ocr"); p.add_argument("file"); p.add_argument("-o", "--output", required=True)
    p.add_argument("--lang"); p.add_argument("--force", action="store_true")
    p = sub.add_parser("extract"); p.add_argument("file"); p.add_argument("-o", "--output", required=True)
    p.add_argument("--pages"); p.add_argument("--tables", action="store_true"); p.add_argument("--careful", action="store_true")
    p = sub.add_parser("compress"); p.add_argument("file"); p.add_argument("-o", "--output", required=True)
    p.add_argument("--mobile", action="store_true")
    p = sub.add_parser("pdfa"); p.add_argument("file"); p.add_argument("-o", "--output", required=True)
    p.add_argument("--level", choices=("2b", "3b"), default="2b")
    p = sub.add_parser("number"); p.add_argument("file"); p.add_argument("-o", "--output", required=True)
    p.add_argument("--format", default="<<1>> / <<n>>")
    p.add_argument("--where", default="footer_center", choices=[f"{a}_{b}" for a in ("header", "footer") for b in ("left", "center", "right")])
    p.add_argument("--skip-first", action="store_true"); p.add_argument("--start", type=int); p.add_argument("--size", type=float, default=9)
    p = sub.add_parser("watermark"); p.add_argument("file"); p.add_argument("text"); p.add_argument("-o", "--output", required=True)
    p.add_argument("--opacity", type=float, default=0.15); p.add_argument("--pages")
    p = sub.add_parser("export"); p.add_argument("file"); p.add_argument("-o", "--output", required=True)
    p = sub.add_parser("preview"); p.add_argument("file"); p.add_argument("png")
    p.add_argument("--pages", type=int, default=2); p.add_argument("--first", type=int, default=1)
    p = sub.add_parser("protect"); p.add_argument("file"); p.add_argument("-o", "--output", required=True)
    p = sub.add_parser("unlock"); p.add_argument("file"); p.add_argument("-o", "--output", required=True)
    a = ap.parse_args()
    try:
        c = a.cmd
        if c == "info": cmd_info(a.file, a.json)
        elif c == "merge": cmd_merge(a.output, a.inputs, a.field_conflicts)
        elif c == "pages": cmd_pages(a.file, a.output, a.keep, a.delete, a.order, a.rotate)
        elif c == "split": cmd_split(a.file, a.outdir, a.every, a.before, a.bookmarks, a.ranges, a.size_mb)
        elif c == "form": cmd_form(a.file)
        elif c == "fill": cmd_fill(a.file, a.data, a.output, a.flatten)
        elif c == "place": cmd_place(a.file, a.items, a.output)
        elif c == "redact":
            if not a.dry_run and not a.output:
                done(False, error="-o OUT is needed (or --dry-run)")
            cmd_redact(a.file, a.output, a.preset, a.find, a.regex, a.dry_run, a.keep_hidden)
        elif c == "audit": cmd_audit(a.file)
        elif c == "ocr": cmd_ocr(a.file, a.output, a.lang, a.force)
        elif c == "extract": cmd_extract(a.file, a.output, a.pages, a.tables, a.careful)
        elif c == "compress": cmd_compress(a.file, a.output, a.mobile)
        elif c == "pdfa": cmd_pdfa(a.file, a.output, a.level)
        elif c == "number": cmd_number(a.file, a.output, a.format, a.where, a.skip_first, a.start, a.size)
        elif c == "watermark": cmd_watermark(a.file, a.output, a.text, a.opacity, a.pages)
        elif c == "export": cmd_export(a.file, a.output)
        elif c == "preview": cmd_preview(a.file, a.png, a.pages, a.first)
        elif c == "protect": cmd_protect(a.file, a.output)
        elif c == "unlock": cmd_unlock(a.file, a.output)
    except FileNotFoundError as e:
        print("RESULT_ERROR " + json.dumps({"error": str(e)}, ensure_ascii=False))
        sys.exit(5)
    except (RuntimeError, ValueError, OSError) as e:
        done(False, error=str(e)[:600])


if __name__ == "__main__":
    main()
