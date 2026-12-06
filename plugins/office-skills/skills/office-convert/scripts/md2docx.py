# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx>=1.1,<2", "docxcompose>=1.4,<2", "lxml>=5,<7", "pyyaml>=6,<7", "babel>=2.14,<3"]
# ///
"""md2docx - Markdown -> DOCX built on a full corporate template in one pass.

Keeps the template's cover, table of contents, headers/footers, page numbering and back cover;
pandoc writes the body with the template's styles; cover placeholders are filled from the
front matter; the TOC and DATE fields are refreshed with page numbers taken from a render.

Usage: md2docx.py IN.md TEMPLATE.(docx|dotx) -o OUT.docx [--set 'placeholder=value'] [--render-cmd CMD]
Last line: RESULT_OK {json} or exit 1 with [md2docx] ERROR: ...
"""
import argparse, copy, datetime, json, os, re, shutil, subprocess, sys, tempfile, zipfile
from pathlib import Path

import yaml
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docxcompose.composer import Composer

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
def q(t): return f"{{{W}}}{t}"


def X(el):
    from lxml import etree
    return etree.tostring(el, encoding="unicode")


def die(msg, code=1):
    print(f"[md2docx] ERROR: {msg}", file=sys.stderr); sys.exit(code)


def warn(msg):
    print(f"[md2docx] WARNING: {msg}", file=sys.stderr)


# ---------------------------------------------------------------- template
def norm_template(tpl: Path, tmp: Path) -> Path:
    """.dotx/.dotm -> .docx: only the main part content type changes."""
    if tpl.suffix.lower() not in (".dotx", ".dotm"):
        return tpl
    out = tmp / (tpl.stem + ".docx")
    with zipfile.ZipFile(tpl) as zi, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            data = zi.read(it.filename)
            if it.filename == "[Content_Types].xml":
                data = re.sub(rb"wordprocessingml\.template\.main\+xml|ms-word\.template\.macroEnabledTemplate\.main\+xml",
                              b"wordprocessingml.document.main+xml", data)
            zo.writestr(it, data)
    return out


KEEP_FORMAT = {"VerbatimChar": ("rFonts",), "SourceCode": ("rFonts",), "Hyperlink": ("color", "u")}


def bare_style(st, have):
    """A copy of a pandoc default style without its formatting, so it looks like Normal (what Word
    shows for an undefined style); code keeps its font, links their colour, headings their level."""
    st = copy.deepcopy(st)
    sid = st.get(q("styleId"))
    for tag in ("pPr", "rPr", "tblPr", "tblStylePr", "trPr", "tcPr"):
        for el in st.findall(q(tag)):
            if tag == "rPr" and sid in KEEP_FORMAT:
                for c in list(el):
                    if c.tag.split("}")[1] not in KEEP_FORMAT[sid]:
                        el.remove(c)
            elif tag == "pPr" and el.find(q("outlineLvl")) is not None:
                for c in list(el):
                    if c.tag != q("outlineLvl"):
                        el.remove(c)
            else:
                st.remove(el)
    b = st.find(q("basedOn"))
    if b is not None and b.get(q("val")) not in have:
        b.set(q("val"), "Normal")
    return st


def add_pandoc_styles(tpl: Path, tmp: Path):
    """Copy into the template the styles pandoc uses that it lacks (FirstParagraph, Compact,
    BodyText, SourceCode, captions...). pandoc does not add them to a custom reference doc;
    Word then falls back to Normal, but LibreOffice may apply heading numbering to them."""
    ref = tmp / "pandoc-default.docx"
    r = subprocess.run(["pandoc", "-o", str(ref), "--print-default-data-file", "reference.docx"], capture_output=True)
    if r.returncode != 0 or not ref.exists():
        return tpl, []
    from lxml import etree
    with zipfile.ZipFile(ref) as z:
        dflt = etree.fromstring(z.read("word/styles.xml"))
    with zipfile.ZipFile(tpl) as z:
        styles = etree.fromstring(z.read("word/styles.xml"))
    have = {s.get(q("styleId")) for s in styles.iter(q("style"))}
    names = {(s.find(q("name")).get(q("val")) or "").lower() for s in styles.iter(q("style")) if s.find(q("name")) is not None}
    added = []
    for st in dflt.iter(q("style")):
        sid = st.get(q("styleId")); nm = st.find(q("name"))
        if sid in have or (nm is not None and (nm.get(q("val")) or "").lower() in names):
            continue
        styles.append(bare_style(st, have)); added.append(sid)
    if not added:
        return tpl, []
    out = tmp / ("styled-" + tpl.name)
    with zipfile.ZipFile(tpl) as zi, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            data = etree.tostring(styles, xml_declaration=True, encoding="UTF-8", standalone=True) \
                if it.filename == "word/styles.xml" else zi.read(it.filename)
            zo.writestr(it, data)
    return out, added


def text_of(el):
    return "".join(t.text or "" for t in el.iter(q("t")))


def style_names(doc):
    return {s.get(q("styleId")): (s.find(q("name")).get(q("val")) if s.find(q("name")) is not None else "")
            for s in doc.styles.element.iter(q("style"))}


def heading_level(el, names):
    if el.tag != q("p"):
        return None
    ps = el.find(f"{q('pPr')}/{q('pStyle')}")
    if ps is None:
        return None
    m = re.match(r"(?i)heading\s*(\d)$", names.get(ps.get(q("val")), "") or "")
    return int(m.group(1)) if m else None


def is_toc(el):
    x = X(el)
    return 'docPartGallery w:val="Table of Contents"' in x or re.search(r"instrText[^>]*>\s*TOC\b", x) is not None


def has_sect(el):
    return el.find(f"{q('pPr')}/{q('sectPr')}") is not None


def plan_regions(doc, names):
    """Return (elems, body_start, back_start, body_sect_para)."""
    elems = [e for e in doc.element.body if e.tag in (q("p"), q("tbl"), q("sdt"))]
    marker = next((i for i, e in enumerate(elems) if text_of(e).strip() in ("{{BODY}}", "[[BODY]]")), None)
    if marker is not None:
        return elems, marker, marker + 1, None
    toc = next((i for i, e in enumerate(elems) if is_toc(e)), None)
    first = (toc + 1) if toc is not None else 0
    bstart = next((i for i in range(first, len(elems)) if heading_level(elems[i], names) == 1), None)
    if bstart is None:
        bstart = next((i for i in range(first, len(elems)) if text_of(elems[i]).strip()), len(elems))
    # back cover: what follows the last page/section break, if it holds no heading but has content
    bend = len(elems)
    for i in range(len(elems) - 1, bstart, -1):
        brk = 'w:type="page"' in X(elems[i]) or has_sect(elems[i])
        if brk:
            tail = elems[i + 1:]
            if tail and not any(heading_level(e, names) for e in tail) and \
               any(text_of(e).strip() or "graphic" in X(e) for e in tail):
                bend = i + 1
            break
    body_sect = next((elems[i] for i in range(bstart, bend) if has_sect(elems[i])), None)
    return elems, bstart, bend, body_sect


# ---------------------------------------------------------------- text replacement
def story_roots(doc):
    roots = [doc.element.body]
    seen = set()
    for s in doc.sections:
        for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer, s.even_page_header, s.even_page_footer):
            try:
                el = hf._element
            except Exception:
                continue
            if id(el) not in seen:
                seen.add(id(el)); roots.append(el)
    return roots


def replace_text(doc, mapping):
    """Replace text inside w:t nodes even when it spans runs; only the overlapping runs change."""
    hits = {}
    for root in story_roots(doc):
        for p in root.iter(q("p")):
            for k, v in mapping.items():
                guard = 0
                while k and guard < 50:
                    guard += 1
                    ts = list(p.iter(q("t")))
                    full = "".join(t.text or "" for t in ts)
                    pos = full.find(k)
                    if pos < 0:
                        break
                    hits[k] = hits.get(k, 0) + 1
                    end, off, first = pos + len(k), 0, True
                    for t in ts:
                        tx = t.text or ""
                        a, b = off, off + len(tx); off = b
                        if b <= pos or a >= end:
                            continue
                        lo, hi = max(pos, a) - a, min(end, b) - a
                        t.text = tx[:lo] + (str(v) if first else "") + tx[hi:]
                        t.set(XML_SPACE, "preserve"); first = False
    return hits


# ---------------------------------------------------------------- tables
def template_table_style(elems, start, end, names):
    for e in elems[start:end]:
        if e.tag == q("tbl"):
            ts = e.find(f"{q('tblPr')}/{q('tblStyle')}")
            if ts is not None:
                return ts.get(q("val"))
    return None


def apply_table_style(sub, style_id):
    n = 0
    for tbl in sub.element.body.iter(q("tbl")):
        pr = tbl.find(q("tblPr"))
        if pr is None:
            continue
        ts = pr.find(q("tblStyle"))
        if ts is None:
            ts = pr.makeelement(q("tblStyle"), {}); pr.insert(0, ts)
        ts.set(q("val"), style_id); n += 1
    return n


# ---------------------------------------------------------------- numbering of headings
ROMAN = [(1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")]


def fmt_num(n, kind):
    if kind in ("lowerLetter", "upperLetter"):
        s = ""
        while n:
            n, r = divmod(n - 1, 26); s = chr(97 + r) + s
        return s.upper() if kind == "upperLetter" else s
    if kind in ("lowerRoman", "upperRoman"):
        s = ""
        for v, r in ROMAN:
            while n >= v:
                s += r; n -= v
        return s.upper() if kind == "upperRoman" else s
    return str(n)


class HeadingNumbers:
    """Computes the label ("1.", "1.2") a numbered heading shows, from the style's numbering."""

    def __init__(self, doc):
        self.levels = {}
        self.counters = {}
        try:
            numbering = doc.part.numbering_part.element
        except Exception:
            numbering = None
        self.num2abs = {}
        self.abs = {}
        if numbering is not None:
            for num in numbering.iter(q("num")):
                a = num.find(q("abstractNumId"))
                if a is not None:
                    self.num2abs[num.get(q("numId"))] = a.get(q("val"))
            for an in numbering.iter(q("abstractNum")):
                lv = {}
                for l in an.iter(q("lvl")):
                    fmt = l.find(q("numFmt")); txt = l.find(q("lvlText")); st = l.find(q("start"))
                    lv[int(l.get(q("ilvl")))] = (fmt.get(q("val")) if fmt is not None else "decimal",
                                                 txt.get(q("val")) if txt is not None else "",
                                                 int(st.get(q("val"))) if st is not None else 1)
                self.abs[an.get(q("abstractNumId"))] = lv
        self.style_num = {}
        for s in doc.styles.element.iter(q("style")):
            np_ = s.find(f"{q('pPr')}/{q('numPr')}")
            if np_ is not None:
                nid = np_.find(q("numId")); il = np_.find(q("ilvl"))
                self.style_num[s.get(q("styleId"))] = (nid.get(q("val")) if nid is not None else None,
                                                        int(il.get(q("val"))) if il is not None else 0)

    def label(self, p):
        ps = p.find(f"{q('pPr')}/{q('pStyle')}")
        local = p.find(f"{q('pPr')}/{q('numPr')}")
        nid, ilvl = self.style_num.get(ps.get(q("val")) if ps is not None else None, (None, 0))
        if local is not None:
            n = local.find(q("numId")); i = local.find(q("ilvl"))
            if n is not None:
                nid = n.get(q("val"))
            if i is not None:
                ilvl = int(i.get(q("val")))
        if not nid or nid == "0" or nid not in self.num2abs:
            return ""
        lv = self.abs.get(self.num2abs[nid], {})
        c = self.counters.setdefault(nid, {})
        c[ilvl] = c.get(ilvl, lv.get(ilvl, ("decimal", "", 1))[2] - 1) + 1
        for deeper in [k for k in c if k > ilvl]:
            del c[deeper]
        fmt, txt, _ = lv.get(ilvl, ("decimal", "", 1))
        if fmt == "none" or not txt:
            return ""
        def sub(m):
            k = int(m.group(1)) - 1
            kind = lv.get(k, ("decimal",))[0]
            return fmt_num(c.get(k, lv.get(k, ("", "", 1))[2]), kind)
        return re.sub(r"%(\d)", sub, txt)


# ---------------------------------------------------------------- TOC
def find_toc(doc, names):
    body = doc.element.body
    for sdt in body.iter(q("sdt")):
        if is_toc(sdt):
            content = sdt.find(q("sdtContent"))
            if content is not None:
                return content
    return None


def toc_levels(content):
    m = re.search(r'TOC[^<]*\\o\s*"(\d)-(\d)"', X(content))
    return (int(m.group(1)), int(m.group(2))) if m else (1, 3)


def build_toc(doc, names, headings, pages):
    """Rewrite the TOC entries from `headings` [(level, label, text, anchor)] and `pages` {anchor: n}.
    Returns True when the TOC had the standard Word structure, else False (left untouched)."""
    content = find_toc(doc, names)
    if content is None:
        return False
    paras = [p for p in content if p.tag == q("p")]
    entries, protos = [], {}
    for p in paras:
        ps = p.find(f"{q('pPr')}/{q('pStyle')}")
        m = re.match(r"(?i)toc\s*(\d)$", names.get(ps.get(q("val")), "") if ps is not None else "")
        if m:
            entries.append(p); protos.setdefault(int(m.group(1)), p)
    if not entries or 1 not in protos:
        return False
    first = entries[0]
    # runs that open the TOC field, from the first entry, kept for the new first entry
    opener = []
    for child in list(first):
        if child.tag == q("pPr"):
            continue
        if child.tag == q("hyperlink"):
            break
        opener.append(child)
    if not any('TOC' in X(c) for c in opener):
        return False
    # runs that close the TOC field when Word put them in the last entry, after its hyperlink
    last, closer, seen = entries[-1], [], False
    for child in list(last):
        if child.tag == q("hyperlink"):
            seen = True
        elif seen and child.tag != q("pPr"):
            closer.append(child)
    lo, hi = toc_levels(first)
    new = []
    for (lvl, label, text, anchor) in headings:
        if not (lo <= lvl <= hi):
            continue
        proto = protos.get(lvl)
        if proto is None:
            proto = protos[max(k for k in protos if k <= lvl)] if any(k <= lvl for k in protos) else protos[1]
        e = copy.deepcopy(proto)
        for c in list(e):
            if c.tag != q("pPr") and c.tag != q("hyperlink"):
                e.remove(c)
        hl = e.find(q("hyperlink"))
        if hl is None:
            return False
        hl.set(q("anchor"), anchor)
        ts = [t for t in hl.iter(q("t"))]
        instr = [t for t in hl.iter(q("instrText"))]
        # text runs before the PAGEREF field: [label, title] or [title]
        field_start = None
        for i, r in enumerate(hl.iter(q("r"))):
            if r.find(q("fldChar")) is not None:
                field_start = r; break
        pre = []
        for r in hl.iter(q("r")):
            if r is field_start:
                break
            pre.extend(r.findall(q("t")))
        post = [t for t in ts if t not in pre]
        if len(pre) >= 2:
            pre[0].text = label; pre[1].text = text
            if not label:  # drop the tab after an empty label
                pass
            for t in pre[2:]:
                t.text = ""
        elif len(pre) == 1:
            pre[0].text = (label + " " if label else "") + text
        for t in pre + post:
            t.set(XML_SPACE, "preserve")
        for it in instr:
            it.text = re.sub(r"PAGEREF\s+\S+", f"PAGEREF {anchor}", it.text or "")
        if post:
            post[-1].text = str(pages.get(anchor, ""))
            for t in post[:-1]:
                t.text = ""
        new.append(e)
    if not new:
        return False
    # put the field opener in the first new entry, right after its pPr
    pos = 1 if new[0].find(q("pPr")) is not None else 0
    for k, c in enumerate(opener):
        new[0].insert(pos + k, copy.deepcopy(c))
    for c in closer:   # without it the TOC field never ends and swallows the body on update
        new[-1].append(copy.deepcopy(c))
    anchor_at = list(content).index(entries[0])
    for e in entries:
        content.remove(e)
    for k, e in enumerate(new):
        content.insert(anchor_at + k, e)
    return True


def add_bookmarks(doc, names, numbers, lo=1, hi=9):
    """Bookmark every heading in the body (as Word's TOC does) and return [(level, label, text, anchor)]."""
    out, n = [], 0
    stamp = int(datetime.datetime.now().timestamp()) % 100000000
    for p in doc.element.body.iter(q("p")):
        lvl = heading_level(p, names)
        if not lvl:
            continue
        label = numbers.label(p)
        txt = text_of(p).strip()
        if not txt:
            continue
        n += 1
        anchor = f"_Toc{stamp + n:09d}"
        bid = str(900000 + n)
        start = p.makeelement(q("bookmarkStart"), {q("id"): bid, q("name"): anchor})
        endb = p.makeelement(q("bookmarkEnd"), {q("id"): bid})
        pos = 1 if p.find(q("pPr")) is not None else 0
        p.insert(pos, start); p.append(endb)
        out.append((lvl, label, txt, anchor))
    return out


# ---------------------------------------------------------------- DATE fields
def word_picture_to_ldml(pic):
    pic = pic.replace("dddd", "EEEE").replace("ddd", "EEE")
    pic = re.sub(r"(?<![Hh])AM/PM", "a", pic)
    return pic


def refresh_dates(doc, when, default_lang):
    """Write the cached result of DATE/CREATEDATE fields, formatted in the run's language."""
    try:
        from babel.dates import format_date, format_datetime
    except Exception:
        return 0
    n = 0
    for root in story_roots(doc):
        for p in root.iter(q("p")):
            runs = list(p.iter(q("r")))
            i = 0
            while i < len(runs):
                it = runs[i].find(q("instrText"))
                if it is not None and re.match(r"\s*(DATE|CREATEDATE|SAVEDATE)\b", it.text or ""):
                    m = re.search(r'\\@\s*"([^"]+)"', it.text)
                    pic = m.group(1) if m else "d/M/yyyy"
                    lang = default_lang
                    rl = runs[i].find(f"{q('rPr')}/{q('lang')}")
                    if rl is not None and rl.get(q("val")):
                        lang = rl.get(q("val"))
                    loc = (lang or "en-US").replace("-", "_")
                    try:
                        value = format_datetime(when, word_picture_to_ldml(pic), locale=loc)
                    except Exception:
                        value = when.strftime("%d/%m/%Y")
                    # find separate ... end and set the first result text
                    j = i + 1; state = "instr"; done = False
                    while j < len(runs):
                        fc = runs[j].find(q("fldChar"))
                        if fc is not None and fc.get(q("fldCharType")) == "separate":
                            state = "result"
                        elif fc is not None and fc.get(q("fldCharType")) == "end":
                            break
                        elif state == "result":
                            for t in runs[j].findall(q("t")):
                                t.text = "" if done else value; done = True
                                t.set(XML_SPACE, "preserve")
                        j += 1
                    n += int(done); i = j
                i += 1
    return n


# ---------------------------------------------------------------- rendering / pages
def render_pdf(docx: Path, pdf: Path, render_cmd: str | None):
    if render_cmd:
        cmd = render_cmd.replace("{in}", str(docx)).replace("{out}", str(pdf))
        r = subprocess.run(cmd, shell=True)
        return r.returncode == 0 and pdf.exists()
    return False


def pdf_pages_text(pdf: Path):
    out = subprocess.run(["pdftotext", "-layout", str(pdf), "-"], capture_output=True, text=True)
    return out.stdout.split("\f") if out.returncode == 0 else []


def norm(s):
    return re.sub(r"\s+", " ", s).strip().lower()


def locate_pages(pages_text, headings, after_page):
    """Page of each heading: the first page, from the previous heading's on, with a line that is
    exactly the heading ("7.3 Recommendations" or the bare title); a mere mention of the words in
    the text does not count unless no page has such a line."""
    pages, cur = {}, after_page
    lines = [[norm(l) for l in t.splitlines() if l.strip()] for t in pages_text]
    ptxt = [norm(t) for t in pages_text]
    for (lvl, label, text, anchor) in headings:
        key = norm(text)
        if not key:
            continue
        exact = {key, norm(f"{label} {text}")} if label else {key}
        hit = next((k for k in range(cur, len(lines)) if any(l in exact for l in lines[k])), None)
        if hit is None:
            hit = next((k for k in range(cur, len(ptxt)) if key in ptxt[k]), None)
        if hit is not None:
            pages[anchor] = hit + 1; cur = hit
    return pages


def drop_orphan_media(doc):
    xml = X(doc.element)
    n = 0
    for rid, rel in list(doc.part.rels.items()):
        if rel.reltype in (RT.IMAGE,) and f'"{rid}"' not in xml:
            doc.part.drop_rel(rid); n += 1
    return n


# ---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("markdown"); ap.add_argument("template")
    ap.add_argument("-o", "--out", required=True)
    ap.add_argument("--set", action="append", default=[], metavar="PLACEHOLDER=VALUE")
    ap.add_argument("--resource-path")
    ap.add_argument("--table-style", help="style id for body tables (default: the first table style of the template's sample body)")
    ap.add_argument("--render-cmd", help="shell command that renders {in} .docx to {out} .pdf for the TOC page numbers "
                                         "(default: the plugin's scripts/oo_render)")
    ap.add_argument("--date", help="date for DATE fields, YYYY-MM-DD (default: front matter 'date' or today)")
    ap.add_argument("--lang", help="document language, e.g. es-ES (default: front matter 'lang', else the template's): "
                    "body proofing language, default language of the document and of DATE fields")
    ap.add_argument("--update-on-open", action="store_true", help="also ask Word to refresh all fields when the file opens")
    a = ap.parse_args()
    if not a.render_cmd:
        oo = Path(__file__).resolve().parents[3] / "scripts" / "oo_render"
        if oo.exists():
            a.render_cmd = f'"{sys.executable}" -I "{oo}" "{{in}}" "{{out}}" >/dev/null'

    md = Path(a.markdown).resolve(); out = Path(a.out).resolve()
    if not md.is_file(): die(f"input not found: {md}", 2)
    if not Path(a.template).is_file(): die(f"template not found: {a.template}", 2)
    if shutil.which("pandoc") is None: die("pandoc not found", 5)
    tmp = Path(tempfile.mkdtemp(prefix=".md2docx-", dir=out.parent))
    report = {"out": str(out)}
    try:
        tpl = norm_template(Path(a.template).resolve(), tmp)
        tpl, added = add_pandoc_styles(tpl, tmp)
        if added: report["styles_added"] = added
        txt = md.read_text(encoding="utf-8")
        m = re.match(r"^---\s*\n(.*?)\n(---|\.\.\.)\s*\n", txt, re.S)
        fm = (yaml.safe_load(m.group(1)) or {}) if m else {}
        mapping = {str(k): ("" if v is None else str(v)) for k, v in (fm.get("template-fields") or {}).items()}
        for s in a.set:
            k, _, v = s.partition("="); mapping[k] = v

        body_md = tmp / "body.md"; body_md.write_text(txt[m.end():] if m else txt, encoding="utf-8")
        body_docx = tmp / "body.docx"
        cmd = ["pandoc", str(body_md), "-f", "markdown+table_captions+simple_tables", f"--reference-doc={tpl}",
               f"--resource-path={a.resource_path or md.parent}", "-o", str(body_docx)]
        lang = a.lang or (str(fm["lang"]) if fm.get("lang") else None)
        if lang: cmd.insert(2, f"--metadata=lang:{lang}")
        r = subprocess.run(cmd, capture_output=True, text=True)
        if r.returncode != 0: die("pandoc failed: " + r.stderr.strip()[:500])

        master = Document(str(tpl)); names = style_names(master)
        elems, bstart, bend, body_sect = plan_regions(master, names)
        report.update(body_start=bstart, back_start=bend, kept_body_section=body_sect is not None)
        tstyle = a.table_style or template_table_style(elems, bstart, bend, names)
        body = master.element.body
        anchor_idx = list(body).index(elems[bstart]) if bstart < len(elems) else len(body) - 1
        for e in elems[bstart:bend]:
            if e is body_sect:
                for c in list(e):
                    if c.tag != q("pPr"): e.remove(c)
                continue
            body.remove(e)
        # back cover separated by a plain page break (no section break): that break was in the
        # removed sample body, so put one back in front of the back cover
        if bend < len(elems) and 'w:type="page"' in X(elems[bend - 1]) and not has_sect(elems[bend - 1]):
            from lxml import etree
            brk = etree.SubElement(etree.SubElement(etree.Element(q("p")), q("r")), q("br"))
            brk.set(q("type"), "page")
            elems[bend].addprevious(brk.getparent().getparent())
            report["back_cover_break"] = True
        sub = Document(str(body_docx))
        if tstyle: report["tables_styled"] = apply_table_style(sub, tstyle); report["table_style"] = tstyle
        comp = Composer(master)
        comp.insert(anchor_idx, sub)

        report["placeholders"] = replace_text(master, mapping)
        missing = [k for k in mapping if k not in report["placeholders"]]
        if missing: warn("placeholders not found in the template: " + ", ".join(missing))
        cp = master.core_properties
        if fm.get("title"): cp.title = str(fm["title"])
        if fm.get("author"):
            cp.author = ", ".join(map(str, fm["author"])) if isinstance(fm["author"], list) else str(fm["author"])

        # DATE fields
        when = None
        for src in (a.date, fm.get("date")):
            if src:
                try:
                    when = datetime.datetime.combine(datetime.date.fromisoformat(str(src)), datetime.time()); break
                except ValueError:
                    pass
        when = when or datetime.datetime.now()
        dl = master.styles.element.find(f"{q('docDefaults')}/{q('rPrDefault')}/{q('rPr')}/{q('lang')}")
        if lang:  # the document's language: proofing for template text too, and DATE fields
            if dl is None:
                rpr = master.styles.element.find(f"{q('docDefaults')}/{q('rPrDefault')}/{q('rPr')}")
                if rpr is not None:
                    dl = rpr.makeelement(q("lang"), {}); rpr.append(dl)
            if dl is not None:
                dl.set(q("val"), lang)
            report["lang"] = lang
        default_lang = dl.get(q("val")) if dl is not None else (lang or "en-US")
        report["date_fields"] = refresh_dates(master, when, default_lang)

        # TOC
        numbers = HeadingNumbers(master)
        headings = add_bookmarks(master, names, numbers)
        report["headings"] = len(headings)
        toc_ok = False
        if find_toc(master, names) is not None:
            toc_ok = build_toc(master, names, headings, {})
            if toc_ok:
                drop_orphan_media(master)
                # the page numbers change the TOC's own length (a longer TOC pushes the body down):
                # render, write the numbers, render again until nothing moves
                pages, rendered = None, False
                for attempt in range(1, 5):
                    probe = tmp / f"probe{attempt}.docx"; comp.save(str(probe))
                    pdf = tmp / f"probe{attempt}.pdf"
                    if not render_pdf(probe, pdf, a.render_cmd):
                        break
                    rendered = True
                    ptxt = pdf_pages_text(pdf)
                    tc = find_toc(master, names)
                    toc_head = next((norm(text_of(p_)) for p_ in tc if p_.tag == q("p") and text_of(p_).strip()), "")
                    first_toc = next((i for i, t in enumerate(ptxt) if toc_head and toc_head in norm(t)), None)
                    after = 0
                    if first_toc is not None:
                        after = first_toc + 1
                        # a long TOC spans pages: skip every page that still shows dot-leader entries
                        while after < len(ptxt) and re.search(r"\.{4,}\s*\d*\s*$", ptxt[after], re.M):
                            after += 1
                    found = locate_pages(ptxt, headings, after)
                    report["toc_pages_found"] = f"{len(found)}/{len(headings)}"
                    report["pages"] = len(ptxt) - (1 if ptxt and not ptxt[-1].strip() else 0)
                    report["toc_passes"] = attempt
                    if found == pages:
                        break   # the numbers written last time match this render
                    pages = found
                    build_toc(master, names, headings, pages)
                else:
                    warn("TOC page numbers still moving after 4 renders; check them or let Word update the TOC")
                if not rendered:
                    warn("no renderer: TOC entries are written without page numbers; Word fills them on open")
                    a.update_on_open = True
            else:
                warn("the template's TOC has no standard entries: Word will rebuild it on open")
                a.update_on_open = True
        report["toc"] = "rebuilt" if toc_ok else ("none" if find_toc(master, names) is None else "update-on-open")
        if a.update_on_open:
            st = master.settings.element
            if st.find(q("updateFields")) is None:
                st.insert(0, st.makeelement(q("updateFields"), {q("val"): "true"}))
        # some templates carry <w:zoom> without w:percent, which fails OOXML schema validation
        zoom = master.settings.element.find(q("zoom"))
        if zoom is not None and zoom.get(q("percent")) is None:
            zoom.set(q("percent"), "100"); report["fixed_zoom"] = True
        report["orphan_media_dropped"] = drop_orphan_media(master)
        comp.save(str(out))
        print("RESULT_OK " + json.dumps(report, ensure_ascii=False))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()
