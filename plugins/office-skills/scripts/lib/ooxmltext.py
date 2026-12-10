"""Text and fonts of OOXML packages (docx/xlsx/pptx and variants) without rendering.

Used by fidelity_check (was the text kept?) and oo_render (did the renderer garble the text?).
Standard library only.
"""
import re, unicodedata
import subprocess
import zipfile
from collections import Counter
from pathlib import Path

KINDS = {"docx": "docx", "docm": "docx", "dotx": "docx", "dotm": "docx", "pptx": "pptx", "pptm": "pptx",
         "potx": "pptx", "xlsx": "xlsx", "xlsm": "xlsx", "xltx": "xlsx"}
TEXT_RX = {"docx": rb"<w:t(?: [^>]*)?>([^<]*)</w:t>", "pptx": rb"<a:t>([^<]*)</a:t>",
           "xlsx": rb"<t(?: [^>]*)?>([^<]*)</t>|<v>([^<]*)</v>"}
TEXT_PARTS = {"docx": r"^word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$",
              "pptx": r"^ppt/(slides|notesSlides)/[^/]+\.xml$", "xlsx": r"^xl/(sharedStrings|worksheets/sheet\d+)\.xml$"}
# fonts actually used (runs, styles, theme major/minor, slides); fontTable only declares them
FONT_RX = rb'w:ascii="([^"]+)"|w:hAnsi="([^"]+)"|<a:latin typeface="([^"+][^"]*)"'
FONT_PARTS = r"(document|styles|theme\d*|slide\d+|slideMaster\d+|slideLayout\d+)\.xml$"


def kind_of(path):
    return KINDS.get(Path(path).suffix.lower().lstrip("."))


def words(text):
    return Counter(re.findall(r"\w+", text.lower()))


FIELD_TOKENS = re.compile(rb'w:fldCharType="(begin|separate|end)"|<w:t(?: [^>]*)?>[^<]*</w:t>|<w:fldSimple\b[^>]*/>|<w:fldSimple\b|</w:fldSimple>')


def strip_field_results(xml):
    """Drop the cached results of fields (dates, page numbers, TOC entries): an app that refreshes
    them changes that text without losing anything."""
    keep, stack, last = [], [], 0
    for m in FIELD_TOKENS.finditer(xml):
        tok = m.group(0)
        if m.group(1) == b"begin":
            stack.append("code")
        elif m.group(1) == b"separate" and stack:
            stack[-1] = "result"
        elif m.group(1) == b"end" and stack:
            stack.pop()
        elif tok.startswith(b"<w:fldSimple") and not tok.endswith(b"/>"):
            stack.append("result")
        elif tok == b"</w:fldSimple>" and stack:
            stack.pop()
        elif tok.startswith(b"<w:t") and "result" in stack:
            keep.append(xml[last:m.start()]); last = m.end()
    keep.append(xml[last:])
    return b"".join(keep)


INS_RX = re.compile(rb"<w:(ins|moveTo)\b[^>]*[^/]>.*?</w:\1>", re.S)
DEL_RX = re.compile(rb"<w:(del|moveFrom)\b[^>]*[^/]>.*?</w:\1>", re.S)
DELTEXT_RX = re.compile(rb"<w:delText(?: [^>]*)?>([^<]*)</w:delText>")


def tracked_view(data, view):
    """Text of a .docx part as Word shows it with tracked changes:
    current  - changes accepted (deleted text left out)
    rejected - changes rejected (insertions left out, deleted text back): what the document said
               before the tracked edits
    markup   - both (what a render with markup shows)"""
    if view == "rejected":
        data = INS_RX.sub(b"", data)
        data = DELTEXT_RX.sub(rb"<w:t>\1</w:t>", data)
    elif view == "markup":
        data = DELTEXT_RX.sub(rb"<w:t>\1</w:t>", data)
    else:
        data = DEL_RX.sub(b"", data)
    return data


def has_tracked_changes(path):
    if kind_of(path) != "docx":
        return False
    with zipfile.ZipFile(path) as z:
        return any(re.search(rb"<w:(ins|del)\b[^>]*[^/]>", z.read(n))
                   for n in z.namelist() if re.search(TEXT_PARTS["docx"], n))


def doc_words(path, view="current", rendered=False):
    """Word counts of the document's own text (for .docx, `view` says how tracked changes count).
    rendered=True leaves out what a PDF export does not print (comments, speaker notes)."""
    kind = kind_of(path)
    if not kind:
        return Counter()
    out = Counter()
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if re.search(TEXT_PARTS[kind], n):
                if rendered and (n.endswith("comments.xml") or "/notesSlides/" in n):
                    continue
                data = z.read(n)
                if kind == "docx":
                    data = strip_field_results(tracked_view(data, view))
                for m in re.findall(TEXT_RX[kind], data):
                    t = b"".join(m) if isinstance(m, tuple) else m
                    out.update(words(t.decode("utf-8", "replace")))
    return out


def doc_fonts(path):
    fonts = set()
    if not kind_of(path):
        return fonts
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if re.search(FONT_PARTS, n):
                for m in re.findall(FONT_RX, z.read(n)):
                    f = next(x for x in m if x).decode("utf-8", "replace")
                    if not f.startswith("+"):
                        fonts.add(f)
    return fonts


def installed_families():
    """Lower-case font family and PostScript names known to fontconfig, or None when fc-list is
    missing. Documents made on Windows or macOS often name a font by its PostScript name (a
    PowerPoint theme with "BrandSans-Regular" for the family "Brand Sans")."""
    try:
        # -f prints the names as they are (the default output escapes "-", "_" and ":")
        out = subprocess.run(["fc-list", "-f", "%{family}\\t%{postscriptname}\\n"], capture_output=True,
                             text=True, timeout=30).stdout
    except Exception:
        return None
    return {f.strip().lower() for line in out.splitlines() for field in line.split("\t")
            for f in field.split(",") if f.strip()}


def fc_escape(name):
    """A font name as an fc-match pattern: "-" would start the size ("Sans-Bold" is "Sans" at
    size "Bold"), ":" the properties and "," the next family."""
    return re.sub(r"([\\:,-])", r"\\\1", name)


def missing_fonts(fonts):
    """Fonts with no installed family of that name and no close substitute (fc-match returns a
    family that does not start with the name, e.g. Courier -> Courier New is fine)."""
    fams = installed_families()
    if fams is None:
        return None
    out = []
    for f in sorted(fonts):
        if f.lower() in fams:
            continue
        try:
            got = subprocess.run(["fc-match", "-f", "%{family},%{postscriptname}", fc_escape(f)],
                                 capture_output=True, text=True, timeout=10).stdout
        except Exception:
            got = ""
        if not any(g.strip().lower().startswith(f.lower()) for g in got.split(",")):
            out.append(f)
    return out


def kept(reference, other):
    """Share of the reference words found in other (1.0 when the reference is empty)."""
    total = sum(reference.values())
    return 1.0 if not total else round(sum((reference & other).values()) / total, 3)


def squeeze(text):
    """Letters and digits only, lower case, without diacritics: 'Sen ̃alizacio n' -> 'senalizacion'."""
    t = unicodedata.normalize("NFD", text.lower())
    return "".join(c for c in t if c.isalnum() and not unicodedata.combining(c))


def found_squeezed(reference, text):
    """Share of the reference words present in text once both are squeezed (accents and the
    spaces some PDF text layers put around accented letters do not count)."""
    total = sum(reference.values())
    if not total:
        return 1.0
    hay = squeeze(text)
    return round(sum(n for w, n in reference.items() if squeeze(w) in hay) / total, 3)


def found_raw(reference, text):
    """Share of the reference words present anywhere in text (lower case, accents kept): for
    renders where words run together, such as tracked changes shown as markup."""
    total = sum(reference.values())
    if not total:
        return 1.0
    hay = text.lower()
    return round(sum(n for w, n in reference.items() if w in hay) / total, 3)


def pdf_text(pdf):
    try:
        return subprocess.run(["pdftotext", str(pdf), "-"], capture_output=True, text=True, timeout=300).stdout
    except Exception:
        return None


def pdf_words(pdf):
    try:
        txt = subprocess.run(["pdftotext", str(pdf), "-"], capture_output=True, text=True, timeout=300).stdout
    except Exception:
        return None
    return words(txt)
