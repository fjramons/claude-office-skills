#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = ["lxml>=5,<7"]
# ///
"""docx_ops.py - minimal, format-preserving operations on a .docx (never the whole file re-saved).

  dump FILE [--json]                      paragraphs (body, headers, footers, notes) with style and
                                          text, tracked changes and comments
  edit FILE EDITS.json -o OUT [--track] [--author NAME] [--date ISO]
                                          find/replace, new paragraphs and comments; with --track they are
                                          tracked (w:ins / w:del) so the user can accept or reject them
  export FILE -o SEGMENTS.json            text to translate or rewrite, one segment per run of text
                                          with the same parent; [[n]]…[[/n]] marks formatting
  diff OLD NEW -o OUT [--author NAME]     redline: NEW with every difference from OLD as tracked
                                          changes (word level; tables row by row and cell by cell);
                                          checks that accepting all gives NEW and rejecting all OLD
  import FILE SEGMENTS.json -o OUT [--update-fields-on-open]
                                          put the edited segments back, keeping every run's format;
                                          TOC entries and cross-references that show a changed
                                          heading get its new text; the option also makes Word
                                          refresh fields (page numbers) on open

Authorship: the saved file gets Last modified by = the editor, a new modified date and revision + 1
(the Author and creation date stay). The editor, and the author of tracked changes and comments,
is the user's identity for the document's organisation (`office-config identity resolve`), else
git user.name, else "Claude" for changes only; --author / --editor override it, --no-touch-props
leaves the properties alone. When tracked changes or comments are added and the identity has an
e-mail and directory id, word/people.xml gets the person (Word then shows their card).

Only the XML parts that change are rewritten; everything else in the package (images, fields,
content controls, custom XML, signatures' parts…) is copied byte for byte. Field codes and field
results (TOC, DATE, PAGE…) and deleted text are never touched. Output: a last line
`RESULT_OK {json}` or `RESULT_ERROR {json}`.

EDITS.json is a list of objects:
  {"find": "text", "replace": "new text"}            replace (one occurrence; error if ambiguous)
  {"find": "text", "replace": "…", "occurrence": 2}  the 2nd occurrence ("all" for every one)
  {"find": "text", "comment": "why"}                 comment anchored on the text
  {"find": "text", "replace": "…", "comment": "…"}   both (the comment explains the change)
  {"after": "text", "paragraphs": [{"text": "…", "style": "heading 5"}, {"text": "…", "like": "text"}]}
                                                     new paragraphs after the one that contains "after";
                                                     each takes a style of the document, or the style,
                                                     numbering and letter format of the paragraph that
                                                     contains "like" ("occurrence" and "comment" work too)
A match never crosses paragraphs. "find" is literal text as `dump` shows it; give enough context
to make it unique. Only the words that differ between "find" and "replace" are changed (the rest
keeps its format and is not marked); "whole": true replaces the whole match.
"""
import copy
import datetime as dt
import json
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_NS = "http://www.w3.org/XML/1998/namespace"
COMMENTS_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
COMMENTS_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
W15 = "http://schemas.microsoft.com/office/word/2012/wordml"
PEOPLE_TYPE = "http://schemas.microsoft.com/office/2011/relationships/people"
PEOPLE_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"

sys.dont_write_bytecode = True   # never write __pycache__ inside the plugin
sys.path.insert(0, str(Path(__file__).resolve().parents[3] / "scripts" / "lib"))
try:
    import officeidentity as oi
except ImportError:   # the skill copied without the plugin's lib: no identity, plain behaviour
    oi = None

# who saves: set by main(). PERSON: add them to word/people.xml
EDITOR = {"name": "", "user_id": "", "source": "", "touch": True, "warning": ""}
PERSON = {"needed": False}


def q(tag):
    return f"{{{W}}}{tag}"


TEXT_CHILDREN = {q("t"): None, q("tab"): "\t", q("br"): "\n", q("cr"): "\n",
                 q("noBreakHyphen"): "‑", q("softHyphen"): "­"}
PLAIN_OK = set(TEXT_CHILDREN) | {q("rPr"), q("lastRenderedPageBreak")}
SKIP_ANCESTORS = {q("del"), q("moveFrom"), q("fldSimple")}
PART_RX = re.compile(r"^word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$")


def done(ok, **kw):
    if EDITOR["name"] and "output" in kw:
        kw["last_modified_by"] = None if not EDITOR["touch"] else EDITOR["name"]
        kw["editor_source"] = EDITOR["source"]
        kw["people_xml"] = bool(PERSON["needed"])
    print(("RESULT_OK " if ok else "RESULT_ERROR ") + json.dumps(kw, ensure_ascii=False))
    sys.exit(0 if ok else 1)


def load(path):
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        parts = {n: etree.fromstring(z.read(n)) for n in names if PART_RX.match(n)}
        if "word/comments.xml" in names:
            parts["word/comments.xml"] = etree.fromstring(z.read("word/comments.xml"))
        if "word/styles.xml" in names:
            parts["word/styles.xml"] = etree.fromstring(z.read("word/styles.xml"))
    return names, parts


def part_order(names):
    def key(n):
        base = Path(n).stem
        order = {"document": 0, "footnotes": 3, "endnotes": 4}
        return (order.get(re.sub(r"\d+$", "", base), 1 if base.startswith("header") else 2), n)
    return sorted([n for n in names if PART_RX.match(n)], key=key)


def update_on_open(src, changed):
    """Ask Word to refresh fields (TOC, cross-references) when the file is opened."""
    with zipfile.ZipFile(src) as z:
        if "word/settings.xml" not in z.namelist():
            return False
        st = changed.get("word/settings.xml")
        st = st if st is not None else etree.fromstring(z.read("word/settings.xml"))
    uf = st.find(q("updateFields"))
    if uf is None:
        uf = etree.Element(q("updateFields"))
        # schema order (CT_Settings): before the first of these, else at the end
        after = [q(t) for t in ("hdrShapeDefaults", "footnotePr", "endnotePr", "compat", "docVars", "rsids")] + \
                ["{http://schemas.openxmlformats.org/officeDocument/2006/math}mathPr"] + \
                [q(t) for t in ("attachedSchema", "themeFontLang", "clrSchemeMapping", "doNotIncludeSubdocsInStats",
                                "doNotAutoCompressPictures", "forceUpgrade", "captions", "readModeInkLockDown",
                                "smartTagType", "schemaLibrary", "shapeDefaults", "doNotEmbedSmartTags",
                                "decimalSymbol", "listSeparator")]
        nxt = next((c for c in st if c.tag in after), None)
        (nxt.addprevious(uf) if nxt is not None else st.append(uf))
    uf.set(q("val"), "true")
    zm = st.find(q("zoom"))   # a w:zoom without w:percent fails schema validation (Word writes it)
    if zm is not None and zm.get(q("percent")) is None:
        zm.set(q("percent"), "100")
    changed["word/settings.xml"] = st
    return True


def _person_parts(z, changed, extra_files):
    """Add the editor to word/people.xml (and its relationship and content type) when they
    authored tracked changes or comments, so that Word links them to the directory."""
    name, uid = EDITOR["name"], EDITOR["user_id"]
    def part(n):
        if n in changed:
            v = changed[n]
            return etree.fromstring(v) if isinstance(v, bytes) else v
        if n in extra_files:
            return extra_files[n]
        return etree.fromstring(z.read(n)) if n in z.namelist() else None
    people = part("word/people.xml")
    if people is None:
        people = etree.Element(f"{{{W15}}}people", nsmap={"w15": W15})
        rels, ct = part("word/_rels/document.xml.rels"), part("[Content_Types].xml")
        ids = {r.get("Id") for r in rels}
        rel = etree.SubElement(rels, f"{{{PKG}}}Relationship")
        rel.set("Id", next(f"rIdP{k}" for k in range(1, 999) if f"rIdP{k}" not in ids))
        rel.set("Type", PEOPLE_TYPE); rel.set("Target", "people.xml")
        ov = etree.SubElement(ct, f"{{{CT}}}Override")
        ov.set("PartName", "/word/people.xml"); ov.set("ContentType", PEOPLE_CT)
        changed["word/_rels/document.xml.rels"] = rels; changed["[Content_Types].xml"] = ct
        extra_files["word/people.xml"] = people
    else:
        changed["word/people.xml"] = people
    old = next((pp for pp in people.iter(f"{{{W15}}}person") if pp.get(f"{{{W15}}}author") == name), None)
    if old is not None and (old.find(f"{{{W15}}}presenceInfo") is not None or not uid):
        return
    if old is not None:
        people.remove(old)
    pe = etree.SubElement(people, f"{{{W15}}}person"); pe.set(f"{{{W15}}}author", name)
    if uid:
        pi = etree.SubElement(pe, f"{{{W15}}}presenceInfo")
        pi.set(f"{{{W15}}}providerId", "AD"); pi.set(f"{{{W15}}}userId", uid)


def save(src, dst, changed: dict, extra_files: dict | None = None):
    """Copy the package, replacing only the parts in `changed` (name -> element or bytes), with
    the editor's authorship (see the module docstring)."""
    extra_files = dict(extra_files or {})
    changed = dict(changed)
    ser = lambda v: v if isinstance(v, bytes) else etree.tostring(v, xml_declaration=True, encoding="UTF-8", standalone=True)
    with zipfile.ZipFile(src) as z:
        # an import or edit that changes nothing gives back the same package: nobody edited it
        edited = bool(extra_files) or any(n not in z.namelist() or ser(v) != z.read(n) for n, v in changed.items())
        if not edited:
            PERSON["needed"] = False; EDITOR["touch"] = False
        if EDITOR["touch"] and EDITOR["warning"]:
            print(EDITOR["warning"], file=sys.stderr)
        if EDITOR["touch"] and EDITOR["name"] and oi and "docProps/core.xml" in z.namelist():
            changed["docProps/core.xml"] = oi.set_last_modified(
                z.read("docProps/core.xml"), EDITOR["name"], dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"))
        if PERSON["needed"] and EDITOR["name"]:
            _person_parts(z, changed, extra_files)
    tmp = Path(dst).with_name(Path(dst).name + ".part")
    with zipfile.ZipFile(src) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            if it.filename in changed:
                v = changed[it.filename]
                data = v if isinstance(v, bytes) else etree.tostring(v, xml_declaration=True, encoding="UTF-8", standalone=True)
                zo.writestr(it, data)
            else:
                zo.writestr(it, zi.read(it.filename))
        for n, v in extra_files.items():
            if n not in zi.namelist():
                zo.writestr(n, v if isinstance(v, bytes) else etree.tostring(v, xml_declaration=True, encoding="UTF-8", standalone=True))
    tmp.replace(dst)


# ---------------------------------------------------------------- reading runs

def in_skipped(el, stop):
    p = el.getparent()
    while p is not None and p is not stop:
        if p.tag in SKIP_ANCESTORS:
            return True
        p = p.getparent()
    return False


class FieldState:
    """Tracks complex fields (w:fldChar) across paragraphs of one part."""
    def __init__(self):
        self.depth = 0

    def feed(self, run):
        """Return True if this run is ordinary text (not a field code or field result)."""
        fc = run.find(q("fldChar"))
        if fc is not None:
            t = fc.get(q("fldCharType"))
            if t == "begin":
                self.depth += 1
            elif t == "end":
                self.depth = max(0, self.depth - 1)
            return False
        return self.depth == 0


def text_runs(p, fs: FieldState):
    """Current-text runs of a paragraph in order (skips deleted text, fields, nested paragraphs)."""
    out = []
    for r in p.iter(q("r")):
        # runs of a nested paragraph (text box) belong to that paragraph
        anc = r.getparent()
        nested = False
        while anc is not None and anc is not p:
            if anc.tag == q("p"):
                nested = True
                break
            anc = anc.getparent()
        if nested:
            continue
        if not fs.feed(r):
            continue
        if in_skipped(r, p) or r.find(q("instrText")) is not None:
            continue
        out.append(r)
    return out


def run_text(r):
    s = []
    for c in r:
        if c.tag == q("t"):
            s.append(c.text or "")
        elif c.tag in TEXT_CHILDREN:
            s.append(TEXT_CHILDREN[c.tag])
    return "".join(s)


def is_plain(r):
    return all(c.tag in PLAIN_OK for c in r)


def paragraphs(root):
    """Top-level-ish paragraphs in document order (nested text-box paragraphs included once)."""
    return list(root.iter(q("p")))


def style_names(parts):
    st = parts.get("word/styles.xml")
    names = {}
    if st is not None:
        for s in st.findall(q("style")):
            n = s.find(q("name"))
            names[s.get(q("styleId"))] = n.get(q("val")) if n is not None else s.get(q("styleId"))
    return names


def para_style(p, names):
    ps = p.find(f"{q('pPr')}/{q('pStyle')}")
    sid = ps.get(q("val")) if ps is not None else None
    return names.get(sid, sid) if sid else ""


# ---------------------------------------------------------------- dump

def cmd_dump(path, as_json):
    names, parts = load(path)
    snames = style_names(parts)
    out, changes = [], []
    comments = {}
    cm = parts.get("word/comments.xml")
    if cm is not None:
        for c in cm.findall(q("comment")):
            comments[c.get(q("id"))] = {"id": c.get(q("id")), "author": c.get(q("author")), "date": c.get(q("date")),
                                        "text": "\n".join("".join(t.text or "" for t in p.iter(q("t"))) for p in c.iter(q("p"))),
                                        "anchor": ""}
    open_anchor = {}
    for part in part_order(names):
        root = parts[part]
        fs = FieldState()
        for i, p in enumerate(paragraphs(root)):
            cur = "".join(run_text(r) for r in text_runs(p, fs))
            marked = []
            for el in p.iter():
                if el.tag == q("commentRangeStart"):
                    open_anchor[el.get(q("id"))] = []
                elif el.tag == q("commentRangeEnd"):
                    cid = el.get(q("id"))
                    if cid in comments and cid in open_anchor:
                        comments[cid]["anchor"] = "".join(open_anchor.pop(cid))[:200]
                elif el.tag in (q("t"), q("delText")):
                    for v in open_anchor.values():
                        v.append(el.text or "")
            kinds = {q("ins"): ("ins", "{+", "+}"), q("del"): ("del", "[-", "-]"),
                     q("moveFrom"): ("moveFrom", "[-", "-]"), q("moveTo"): ("moveTo", "{+", "+}")}
            for el in p.iter(*kinds):   # document order
                if el.getparent().tag == q("rPr"):
                    continue   # a paragraph-mark revision, not text
                txt = "".join(t.text or "" for t in el.iter(q("t"), q("delText")))
                if txt:
                    kind, a, b = kinds[el.tag]
                    changes.append({"part": part, "para": i, "type": kind, "author": el.get(q("author")),
                                    "date": el.get(q("date")), "text": txt})
                    marked.append(a + txt + b)
            fields = [re.split(r"\s+", (it.text or "").strip())[0] for it in p.iter(q("instrText")) if (it.text or "").strip()]
            fields += [re.split(r"\s+", (f.get(q("instr")) or "").strip())[0] for f in p.iter(q("fldSimple"))]
            if cur.strip() or marked or fields:
                out.append({"part": part, "para": i, "style": para_style(p, snames), "text": cur,
                            **({"changes": marked} if marked else {}), **({"fields": fields} if fields else {})})
    if as_json:
        print(json.dumps({"paragraphs": out, "tracked_changes": changes, "comments": list(comments.values())},
                         ensure_ascii=False, indent=1))
    else:
        for o in out:
            tag = Path(o["part"]).stem
            print(f"[{tag} {o['para']}] ({o['style'] or 'Normal'}) {o['text']}"
                  + (f"   fields: {' '.join(o['fields'])}" if o.get("fields") else "")
                  + (f"   changes: {' '.join(o['changes'])}" if o.get("changes") else ""))
        if changes:
            print(f"\n# {len(changes)} tracked changes")
            for c in changes:
                print(f"  {c['type']:<8} {c['author'] or '?'} {c['date'] or ''} [{Path(c['part']).stem} {c['para']}] {c['text']!r}")
        if comments:
            print(f"\n# {len(comments)} comments")
            for c in comments.values():
                print(f"  #{c['id']} {c['author'] or '?'} {c['date'] or ''} on {c['anchor']!r}: {c['text']}")
    done(True, paragraphs=len(out), tracked_changes=len(changes), comments=len(comments))


# ---------------------------------------------------------------- edit

def normalise(p, runs):
    """Split plain runs so each has one text child; returns the new run list (format kept)."""
    new = []
    for r in runs:
        kids = [c for c in r if c.tag in TEXT_CHILDREN]
        if not is_plain(r) or len(kids) <= 1:
            new.append(r)
            continue
        rpr = r.find(q("rPr"))
        parent, idx = r.getparent(), r.getparent().index(r)
        parent.remove(r)
        for k, c in enumerate(kids):
            nr = etree.Element(q("r"), nsmap=r.nsmap)
            for a, v in r.attrib.items():
                nr.set(a, v)
            if rpr is not None:
                nr.append(copy.deepcopy(rpr))
            nr.append(c)
            parent.insert(idx + k, nr)
            new.append(nr)
    return new


def split_run(r, at):
    """Split a run with one w:t at character `at`; returns (left, right)."""
    t = r.find(q("t"))
    txt = t.text or ""
    right = copy.deepcopy(r)
    t.text = txt[:at]
    rt = right.find(q("t"))
    rt.text = txt[at:]
    for el in (t, rt):
        if el.text != el.text.strip():
            el.set(f"{{{XML_NS}}}space", "preserve")
    r.addnext(right)
    return r, right


def make_run(like, text):
    nr = etree.Element(q("r"))
    rpr = like.find(q("rPr")) if like is not None else None
    if rpr is not None:
        nr.append(copy.deepcopy(rpr))
    t = etree.SubElement(nr, q("t"))
    t.text = text
    t.set(f"{{{XML_NS}}}space", "preserve")
    return nr


class Ids:
    def __init__(self, parts):
        m = 0
        for root in parts.values():
            for el in root.iter():
                v = el.get(q("id"))
                if v is not None and v.lstrip("-").isdigit():
                    m = max(m, int(v))
        self.n = m

    def next(self):
        self.n += 1
        return str(self.n)


def find_matches(p, fs_snapshot_runs, needle):
    text = "".join(run_text(r) for r in fs_snapshot_runs)
    return [m.start() for m in re.finditer(re.escape(needle), text)], text


# numbers with thousands/decimal separators are one token: "8.400" -> "8.900" is one change
TOKEN_RX = re.compile(r"\d+(?:[.,'\u00a0\u202f]\d+)*|\w+|\s+|[^\w\s]")


def tokens(text):
    return TOKEN_RX.findall(text)


def trim_common(needle, repl):
    """Keep only the words that differ: ("el informe final antes", "el informe definitivo antes")
    -> offset of "final", "final", "definitivo". Unchanged words keep their own format and are
    not marked as changed."""
    a, b = tokens(needle), tokens(repl)
    i = 0
    while i < min(len(a), len(b)) and a[i] == b[i]:
        i += 1
    j = 0
    while j < min(len(a), len(b)) - i and a[-1 - j] == b[-1 - j]:
        j += 1
    if i == 0 and j == 0:
        return 0, needle, repl
    return len("".join(a[:i])), "".join(a[i:len(a) - j]), "".join(b[i:len(b) - j])


def apply_one(p, runs, start, needle, edit, ctx):
    """Apply one edit at character `start` of the paragraph's current text."""
    if "replace" in edit and not edit.get("whole"):
        off, n2, r2 = trim_common(needle, edit["replace"])
        if n2 or r2:
            if not n2:   # pure insertion: anchor on the word before it
                return insert_at(p, runs, start + off, r2, edit, ctx)
            start, needle, edit = start + off, n2, {**edit, "replace": r2}
    runs = normalise(p, runs)
    end = start + len(needle)
    # locate and split boundary runs
    pos, sel = 0, []
    for r in list(runs):
        L = len(run_text(r))
        a, b = pos, pos + L
        pos = b
        if b <= start or a >= end:
            continue
        if not is_plain(r) or r.find(q("t")) is None:
            sel.append(r)
            continue
        if a < start:
            _, r = split_run(r, start - a)
            a = start
        if b > end:
            r, _ = split_run(r, end - a)
        sel.append(r)
    if not sel:
        return False
    first, last = sel[0], sel[-1]
    anchor_first, anchor_last = first, last
    if "replace" in edit:
        new_text = edit["replace"]
        if ctx["track"]:
            for r in sel:
                d = etree.Element(q("del"))
                d.set(q("id"), ctx["ids"].next()); d.set(q("author"), ctx["author"]); d.set(q("date"), ctx["date"])
                r.addprevious(d)
                d.append(r)
                for t in r.findall(q("t")):
                    t.tag = q("delText")
            anchor_first = sel[0].getparent()
            anchor_last = sel[-1].getparent()
            if new_text:
                ins = etree.Element(q("ins"))
                ins.set(q("id"), ctx["ids"].next()); ins.set(q("author"), ctx["author"]); ins.set(q("date"), ctx["date"])
                ins.append(make_run(first, new_text))
                anchor_last.addnext(ins)
                anchor_last = ins
        else:
            if new_text:
                nr = make_run(first, new_text)
                first.addprevious(nr)
                anchor_first = anchor_last = nr
            else:
                anchor_first = anchor_last = None
            for r in sel:
                r.getparent().remove(r)
    if "comment" in edit:
        if anchor_first is None:   # deleted untracked: anchor on the spot
            return True
        cid = ctx["ids"].next()
        s = etree.Element(q("commentRangeStart")); s.set(q("id"), cid)
        e = etree.Element(q("commentRangeEnd")); e.set(q("id"), cid)
        ref = etree.Element(q("r"))
        rr = etree.SubElement(ref, q("commentReference")); rr.set(q("id"), cid)
        anchor_first.addprevious(s)
        anchor_last.addnext(e)
        e.addnext(ref)
        ctx["new_comments"].append((cid, edit["comment"]))
    return True


def insert_at(p, runs, pos, text, edit, ctx):
    """Insert `text` at character `pos` (a pure insertion, nothing deleted)."""
    runs = normalise(p, runs)
    acc, target = 0, None
    for r in runs:
        L = len(run_text(r))
        if acc < pos <= acc + L and is_plain(r) and r.find(q("t")) is not None:
            if pos < acc + L:
                r, _ = split_run(r, pos - acc)
            target = r
            break
        acc += L
    if target is None:
        return False
    nr = make_run(target, text)
    if ctx["track"]:
        ins = etree.Element(q("ins"))
        ins.set(q("id"), ctx["ids"].next()); ins.set(q("author"), ctx["author"]); ins.set(q("date"), ctx["date"])
        ins.append(nr)
        target.addnext(ins)
        node = ins
    else:
        target.addnext(nr)
        node = nr
    if "comment" in edit:
        cid = ctx["ids"].next()
        s_ = etree.Element(q("commentRangeStart")); s_.set(q("id"), cid)
        e_ = etree.Element(q("commentRangeEnd")); e_.set(q("id"), cid)
        ref = etree.Element(q("r")); etree.SubElement(ref, q("commentReference")).set(q("id"), cid)
        node.addprevious(s_); node.addnext(e_); e_.addnext(ref)
        ctx["new_comments"].append((cid, edit["comment"]))
    return True


# ---------------------------------------------------------------- edit: new paragraphs

class Refuse(Exception):
    def __init__(self, status, **kw):
        super().__init__(status)
        self.info = {"status": status, **kw}


MARKS = {q("ins"), q("del"), q("moveFrom"), q("moveTo"), q("rPrChange")}


def find_paragraphs(names, parts, needle):
    """[(part, paragraph, field depth at its end)] whose current text contains `needle`."""
    hits = []
    for part in part_order(names):
        fs = FieldState()
        for p in paragraphs(parts[part]):
            if needle in "".join(run_text(r) for r in text_runs(p, fs)):
                hits.append((part, p, fs.depth))
    return hits


def model_format(p):
    """(pPr, rPr) to write another paragraph like `p`, without its section break or the tracked
    changes it carries: those belong to whoever made them."""
    ppr = copy.deepcopy(p.find(q("pPr"))) if p.find(q("pPr")) is not None else etree.Element(q("pPr"))
    for x in [x for x in ppr if x.tag in (q("sectPr"), q("pPrChange"))]:
        ppr.remove(x)
    for holder in (ppr.find(q("rPr")), ppr.find(q("numPr"))):
        for x in [x for x in (holder if holder is not None else []) if x.tag in MARKS | {q("numberingChange")}]:
            holder.remove(x)
    # the letter format of most of its text, not that of a bold label or a link
    weight, best = {}, {}
    for r in text_runs(p, FieldState()):
        if any(a.tag == q("hyperlink") for a in r.iterancestors()):
            continue
        rpr = copy.deepcopy(r.find(q("rPr"))) if r.find(q("rPr")) is not None else etree.Element(q("rPr"))
        for x in [x for x in rpr if x.tag in MARKS]:
            rpr.remove(x)
        key = etree.tostring(rpr)
        weight[key] = weight.get(key, 0) + len(run_text(r)); best[key] = rpr
    rpr = best[max(weight, key=weight.get)] if weight else None
    return ppr, rpr if rpr is not None and len(rpr) else None


def new_paragraph(spec, names, parts):
    if not isinstance(spec, dict) or not str(spec.get("text", "")).strip() or ("style" in spec) == ("like" in spec):
        raise Refuse("invalid", hint='each paragraph needs "text" and either "style" or "like"')
    rpr = None
    if "like" in spec:
        models = [p for _, p, _ in find_paragraphs(names, parts, spec["like"])]
        if not models:
            raise Refuse("like_not_found", like=spec["like"])
        formats = {etree.tostring(f) for f in (model_format(m)[0] for m in models)}
        if len(formats) > 1:
            raise Refuse("like_ambiguous", like=spec["like"], matches=len(models), hint="give a longer text")
        ppr, rpr = model_format(models[0])
    else:
        squash = lambda t: re.sub(r"[\s_-]", "", t or "").lower()
        known = {}
        st = parts.get("word/styles.xml")
        for x in (st.findall(q("style")) if st is not None else []):
            if x.get(q("type")) == "paragraph":
                n = x.find(q("name"))
                known[x.get(q("styleId"))] = n.get(q("val")) if n is not None else x.get(q("styleId"))
        sid = next((k for k, v in known.items() if squash(spec["style"]) in (squash(k), squash(v))), None)
        if sid is None:
            raise Refuse("style_not_found", style=spec["style"], styles_in_document=sorted(known.values())[:60])
        ppr = etree.Element(q("pPr")); etree.SubElement(ppr, q("pStyle")).set(q("val"), sid)
    p = etree.Element(q("p"))
    if len(ppr):
        p.append(ppr)
    r = etree.SubElement(p, q("r"))
    if rpr is not None:
        r.append(rpr)
    for piece in re.split(r"(\t|\n)", spec["text"]):
        if piece in ("\t", "\n"):
            etree.SubElement(r, q("tab" if piece == "\t" else "br"))
        elif piece:
            t = etree.SubElement(r, q("t")); t.text = piece; t.set(f"{{{XML_NS}}}space", "preserve")
    return p


def insert_after(ed, names, parts, ctx):
    """Insert ed["paragraphs"] after the paragraph that contains ed["after"]; returns its part."""
    needle, specs = ed.get("after"), ed.get("paragraphs")
    if not needle or not isinstance(specs, list) or not specs:
        raise Refuse("invalid", hint='needs "after" and a list of "paragraphs"')
    hits, occ = find_paragraphs(names, parts, needle), ed.get("occurrence")
    if not hits:
        raise Refuse("not_found", hint="use the text of a paragraph as dump shows it; field results (TOC, dates) do not count")
    if occ is None and len(hits) > 1:
        raise Refuse("ambiguous", matches=len(hits), hint='add "occurrence": N, or a longer text')
    if occ is not None and not (type(occ) is int and 0 < occ <= len(hits)):
        raise Refuse("occurrence_out_of_range", matches=len(hits))
    part, anchor, depth = hits[(occ or 1) - 1]
    ppr = anchor.find(q("pPr"))
    if depth:
        raise Refuse("in_field_or_deleted", hint="that paragraph is inside a field such as the TOC")
    if ppr is not None and ppr.find(q("sectPr")) is not None:
        raise Refuse("section_break", hint="that paragraph ends a section: anchor on the one before it")
    marks = {c.tag for c in ppr.find(q("rPr"))} if ppr is not None and ppr.find(q("rPr")) is not None else set()
    if marks & {q("del"), q("moveFrom")}:
        raise Refuse("in_field_or_deleted", hint="someone proposes deleting the end of that paragraph: use another anchor")
    news = [new_paragraph(x, names, parts) for x in specs]     # all of them, before touching anything
    place = anchor
    if anchor.getparent().tag == q("sdtContent") and anchor.getnext() is None:
        place = anchor.getparent().getparent()                 # after the content control, not inside it
    after = place.getnext()
    while after is not None and after.tag in (q("bookmarkStart"), q("bookmarkEnd"), q("proofErr"), q("permStart"), q("permEnd"),
                                              q("commentRangeStart"), q("commentRangeEnd")):
        after = after.getnext()
    old = model_format(anchor)[0]
    for n in reversed(news):
        place.addnext(n)
    if ed.get("comment"):       # before tracking: its mark must go too if the paragraph is rejected
        cid, first = ctx["ids"].next(), news[0]
        s_, e_, ref = etree.Element(q("commentRangeStart")), etree.Element(q("commentRangeEnd")), etree.Element(q("r"))
        s_.set(q("id"), cid); e_.set(q("id"), cid); etree.SubElement(ref, q("commentReference")).set(q("id"), cid)
        body = [c for c in first if c.tag != q("pPr")]
        body[0].addprevious(s_); body[-1].addnext(e_); e_.addnext(ref)
        ctx["new_comments"].append((cid, ed["comment"]))
    if ctx["track"]:
        for n in news:
            _wrap_runs(n, "ins", ctx)
        if (after is not None and after.tag == q("p")) or place is not anchor:
            for n in news:
                _mark_para(n, "ins", ctx)
        else:
            # Last paragraph of a cell, of the document or before a table: its mark cannot be removed, so
            # rejecting would leave an empty paragraph. As Word does, the inserted mark is the anchor's, and
            # the last new paragraph remembers the anchor's format to give it back.
            for n in [anchor, *news[:-1]]:
                if n is not anchor or q("ins") not in marks:
                    _mark_para(n, "ins", ctx)
            lp = news[-1].find(q("pPr"))
            if lp is None:
                lp = etree.Element(q("pPr")); news[-1].insert(0, lp)
            if old.find(q("rPr")) is not None:
                old.remove(old.find(q("rPr")))
            change = _rev("pPrChange", ctx); change.append(old); lp.append(change)
    return part


def comments_part(parts, ctx):
    root = parts.get("word/comments.xml")
    created = root is None
    if created:
        root = etree.Element(q("comments"), nsmap={"w": W, "r": R})
    # a directory name's unit suffix ("Jane Doe (ABC1 R)") is not part of the initials
    initials = "".join(w[0] for w in re.sub(r"\s*\(.*?\)", "", ctx["author"]).split()[:3]).upper() or "C"
    for cid, text in ctx["new_comments"]:
        c = etree.SubElement(root, q("comment"))
        c.set(q("id"), cid); c.set(q("author"), ctx["author"]); c.set(q("date"), ctx["date"]); c.set(q("initials"), initials)
        for k, line in enumerate(text.split("\n")):
            p = etree.SubElement(c, q("p"))
            if k == 0:
                rr = etree.SubElement(p, q("r"))
                rpr = etree.SubElement(rr, q("rPr"))
                etree.SubElement(rpr, q("rStyle")).set(q("val"), "CommentReference")
                etree.SubElement(rr, q("annotationRef"))
            r = etree.SubElement(p, q("r"))
            t = etree.SubElement(r, q("t")); t.text = line
            t.set(f"{{{XML_NS}}}space", "preserve")
    return root, created


def cmd_edit(path, edits_path, out, track, author, date, refresh=False):
    edits = json.loads(Path(edits_path).read_text(encoding="utf-8"))
    if not isinstance(edits, list):
        done(False, error="EDITS.json must be a list")
    names, parts = load(path)
    ctx = {"track": track, "author": author, "date": date, "ids": Ids(parts), "new_comments": []}
    changed, report = set(), []
    for n, ed in enumerate(edits):
        if "after" in ed:
            try:
                changed.add(insert_after(ed, names, parts, ctx))
                report.append({"edit": n, "after": ed["after"], "status": "applied", "count": 1, "paragraphs": len(ed["paragraphs"])})
            except Refuse as e:
                report.append({"edit": n, "after": ed["after"], **e.info})
            continue
        needle = ed.get("find", "")
        if not needle or not ({"replace", "comment"} & set(ed)):
            report.append({"edit": n, "status": "invalid"}); continue
        occ = ed.get("occurrence", 1 if "occurrence" in ed else None)
        hits = []   # (part, paragraph index, start)
        for part in part_order(names):
            fs = FieldState()
            for i, p in enumerate(paragraphs(parts[part])):
                runs = text_runs(p, fs)
                starts, _ = find_matches(p, runs, needle)
                hits += [(part, i, s) for s in starts]
        if not hits:
            raw = any(needle in "".join(t.text or "" for t in p.iter(q("t"), q("delText")))
                      for part in part_order(names) for p in paragraphs(parts[part]))
            report.append({"edit": n, "find": needle, "status": "in_field_or_deleted" if raw else "not_found",
                           **({"hint": "the text is a field result (TOC, date, page…) or deleted text: change the field "
                                       "or its source instead"} if raw else {})}); continue
        if occ is None and len(hits) > 1:
            report.append({"edit": n, "find": needle, "status": "ambiguous", "matches": len(hits),
                           "hint": "add \"occurrence\": N or \"all\", or a longer find text"}); continue
        chosen = hits if occ == "all" else ([hits[occ - 1]] if isinstance(occ, int) and 0 < occ <= len(hits) else hits[:1] if occ is None else [])
        if not chosen:
            report.append({"edit": n, "find": needle, "status": "occurrence_out_of_range", "matches": len(hits)}); continue
        # apply from the last hit backwards so earlier offsets stay valid
        applied = 0
        for part, i, s in sorted(chosen, key=lambda h: (h[0], h[1], h[2]), reverse=True):
            fs = FieldState()
            plist = paragraphs(parts[part])
            for k, p in enumerate(plist):   # replay field state up to paragraph i
                runs = text_runs(p, fs)
                if k == i:
                    if apply_one(p, runs, s, needle, ed, ctx):
                        applied += 1; changed.add(part)
                    break
        report.append({"edit": n, "find": needle, "status": "applied", "count": applied})
    extra = {}
    if ctx["new_comments"]:
        root, created = comments_part(parts, ctx)
        if created:
            extra["word/comments.xml"] = root
            with zipfile.ZipFile(path) as z:
                rels = etree.fromstring(z.read("word/_rels/document.xml.rels"))
                ct = etree.fromstring(z.read("[Content_Types].xml"))
            ids = {r.get("Id") for r in rels}
            rid = next(f"rIdC{k}" for k in range(1, 999) if f"rIdC{k}" not in ids)
            rel = etree.SubElement(rels, f"{{{PKG}}}Relationship")
            rel.set("Id", rid); rel.set("Type", COMMENTS_TYPE); rel.set("Target", "comments.xml")
            ov = etree.SubElement(ct, f"{{{CT}}}Override")
            ov.set("PartName", "/word/comments.xml"); ov.set("ContentType", COMMENTS_CT)
            parts["word/_rels/document.xml.rels"] = rels
            parts["[Content_Types].xml"] = ct
            changed |= {"word/_rels/document.xml.rels", "[Content_Types].xml"}
        else:
            changed.add("word/comments.xml")
    if Path(out).resolve() == Path(path).resolve():
        done(False, error="OUT must be a new file; never write over the input")
    to_save = {k: parts[k] for k in changed}
    if refresh:
        update_on_open(path, to_save)
    PERSON["needed"] = ctx["author"] == EDITOR["name"] and (track or bool(ctx["new_comments"]))
    save(path, out, to_save, extra)
    bad = [r for r in report if r["status"] != "applied"]
    print(json.dumps(report, ensure_ascii=False, indent=1), file=sys.stderr)
    added = sum(r.get("paragraphs", 0) for r in report)
    done(not bad, output=str(out), applied=sum(r.get("count", 0) for r in report), tracked=track,
         **({"paragraphs_inserted": added} if added else {}),
         comments_added=len(ctx["new_comments"]), problems=bad)


# ---------------------------------------------------------------- export / import (translation)

MARK_RX = re.compile(r"\[\[(/?)(\d+)\]\]")


def rpr_key(r):
    rpr = r.find(q("rPr"))
    return etree.tostring(rpr) if rpr is not None else b""


def chunks(root):
    """Groups of consecutive plain text runs that share a parent, in document order."""
    fs = FieldState()
    res = []
    for p in paragraphs(root):
        cur, parent = [], None
        def flush():
            nonlocal cur
            if cur and "".join(run_text(r) for r in cur).strip():
                res.append(cur)
            cur = []
        prev = None
        for r in text_runs(p, fs):
            if not is_plain(r) or not run_text(r):
                flush(); prev = None; continue
            if prev is not None and (r.getparent() is not parent or r.getprevious() is not prev):
                # siblings between runs (bookmarks, proofErr) are kept in place: only adjacent
                # runs, or runs separated by markers only, are grouped
                between = []
                if r.getparent() is parent:
                    sib = prev.getnext()
                    while sib is not None and sib is not r:
                        between.append(sib); sib = sib.getnext()
                if r.getparent() is not parent or any(b.tag not in (q("proofErr"),) for b in between):
                    flush()
            parent = r.getparent()
            cur.append(r); prev = r
        flush()
    return res


def chunk_markup(ch):
    """(text, base run, {marker: run}) for a chunk. Text in the chunk's main format (the one with
    the most characters) is left unmarked; every other format gets a [[n]]…[[/n]] marker."""
    sizes, first = {}, {}
    for r in ch:
        k = rpr_key(r)
        sizes[k] = sizes.get(k, 0) + len(run_text(r))
        first.setdefault(k, r)
    base = max(sizes, key=lambda k: (sizes[k], -ch.index(first[k])))
    marker, protos = {}, {}
    for r in ch:
        k = rpr_key(r)
        if k != base and k not in marker:
            marker[k] = len(marker) + 1
            protos[marker[k]] = r
    out, open_m = [], None
    for r in ch:
        m = marker.get(rpr_key(r))
        if m != open_m:
            if open_m:
                out.append(f"[[/{open_m}]]")
            if m:
                out.append(f"[[{m}]]")
            open_m = m
        out.append(run_text(r))
    if open_m:
        out.append(f"[[/{open_m}]]")
    return "".join(out), first[base], protos


def cmd_export(path, out):
    names, parts = load(path)
    segs = []
    for part in part_order(names):
        for c, ch in enumerate(chunks(parts[part])):
            segs.append({"id": f"{part}#{c}", "text": chunk_markup(ch)[0]})
    Path(out).write_text(json.dumps({"source": Path(path).name, "segments": segs}, ensure_ascii=False, indent=1), encoding="utf-8")
    done(True, output=str(out), segments=len(segs),
         note="edit only the 'text' values; keep every [[n]]…[[/n]] pair around the words that carry that format (it may move), and tabs and line breaks")


def parse_marked(text, nmarkers):
    """[(marker or None, text)]; None = the chunk's main format."""
    out, pos, open_g = [], 0, None
    for m in MARK_RX.finditer(text):
        piece = text[pos:m.start()]
        closing, g = m.group(1) == "/", int(m.group(2))
        if g < 1 or g > nmarkers:
            raise ValueError(f"marker [[{g}]] does not exist here (1..{nmarkers})")
        if closing:
            if open_g != g:
                raise ValueError(f"[[/{g}]] without [[{g}]]")
            out.append((g, piece)); open_g = None
        else:
            if open_g is not None:
                raise ValueError(f"[[{g}]] inside [[{open_g}]]")
            if piece:
                out.append((None, piece))
            open_g = g
        pos = m.end()
    if open_g is not None:
        raise ValueError(f"[[{open_g}]] not closed")
    if text[pos:]:
        out.append((None, text[pos:]))
    return out


def fill_run(r, text):
    for c in [c for c in r if c.tag in TEXT_CHILDREN]:
        r.remove(c)
    parts = re.split(r"(\t|\n)", text)
    for s in parts:
        if s == "\t":
            etree.SubElement(r, q("tab"))
        elif s == "\n":
            etree.SubElement(r, q("br"))
        elif s:
            t = etree.SubElement(r, q("t")); t.text = s
            t.set(f"{{{XML_NS}}}space", "preserve")


def para_texts(root):
    fs = FieldState()
    return {p: "".join(run_text(r) for r in text_runs(p, fs)) for p in paragraphs(root)}


def refresh_field_results(root, mapping):
    """Put the new text of renamed headings into the cached results of TOC and REF fields (a
    TOC entry "Bienvenida" becomes "Welcome"), so the document reads right before fields are
    updated. Page numbers and anything not matching a heading exactly are left alone."""
    stack, seg, n = [], [], 0

    def flush():
        nonlocal seg, n
        txt = "".join(t.text or "" for t in seg)
        key = txt.strip()
        if key in mapping and seg:
            lead, trail = txt[:len(txt) - len(txt.lstrip())], txt[len(txt.rstrip()):]
            seg[0].text = lead + mapping[key] + trail
            seg[0].set(f"{{{XML_NS}}}space", "preserve")
            for t in seg[1:]:
                t.text = ""
            n += 1
        seg = []

    for el in root.iter(q("fldChar"), q("instrText"), q("t"), q("tab"), q("br"), q("p")):
        if el.tag == q("fldChar"):
            flush()
            typ = el.get(q("fldCharType"))
            if typ == "begin":
                stack.append({"type": None, "result": False})
            elif typ == "separate" and stack:
                stack[-1]["result"] = True
            elif typ == "end" and stack:
                stack.pop()
        elif el.tag == q("instrText"):
            if stack and stack[-1]["type"] is None and (el.text or "").strip():
                stack[-1]["type"] = el.text.split()[0].upper()
        elif el.tag == q("t"):
            if stack and stack[-1]["result"] and stack[-1]["type"] in ("TOC", "REF") and not in_skipped(el, root):
                seg.append(el)
        else:
            flush()
    flush()
    return n


def cmd_import(path, segs_path, out, refresh=False):
    data = json.loads(Path(segs_path).read_text(encoding="utf-8"))
    segs = {s["id"]: s["text"] for s in data["segments"]}
    names, parts = load(path)
    changed, errors, n = set(), [], 0
    before = para_texts(parts["word/document.xml"])
    for part in part_order(names):
        for c, ch in enumerate(chunks(parts[part])):
            sid = f"{part}#{c}"
            if sid not in segs:
                errors.append({"id": sid, "error": "missing (export and import must use the same file)"}); continue
            orig, base, protos = chunk_markup(ch)
            if segs[sid] == orig:
                continue
            try:
                pieces = parse_marked(segs[sid], len(protos))
            except ValueError as e:
                errors.append({"id": sid, "error": str(e), "text": segs[sid][:120]}); continue
            # rebuild: one run per piece, formatted like its group (unmarked text like group 1)
            anchor = ch[0]
            new_runs = []
            for g, txt in pieces:
                if not txt:
                    continue
                nr = copy.deepcopy(protos[g] if g else base)
                fill_run(nr, txt)
                new_runs.append(nr)
            for nr in new_runs:
                anchor.addprevious(nr)
            for r in ch:
                r.getparent().remove(r)
            changed.add(part); n += 1
    if errors:
        done(False, errors=errors[:20], error_count=len(errors))
    if Path(out).resolve() == Path(path).resolve():
        done(False, error="OUT must be a new file; never write over the input")
    toc = 0
    if "word/document.xml" in changed:
        after = para_texts(parts["word/document.xml"])
        mapping = {}
        for p, old_t in before.items():
            new_t = after.get(p, old_t)
            if old_t.strip() and new_t.strip() and old_t.strip() != new_t.strip():
                mapping.setdefault(old_t.strip(), new_t.strip())
        toc = refresh_field_results(parts["word/document.xml"], mapping)
    to_save = {k: parts[k] for k in changed}
    if refresh:
        update_on_open(path, to_save)
    save(path, out, to_save)
    done(True, output=str(out), segments_changed=n, toc_and_ref_entries_updated=toc, fields_refresh_on_open=refresh)


# ---------------------------------------------------------------- diff (redline of two versions)

def _rev(tag, ctx):
    el = etree.Element(q(tag))
    el.set(q("id"), ctx["ids"].next()); el.set(q("author"), ctx["author"]); el.set(q("date"), ctx["date"])
    return el


def _para_field_flags(root):
    """{paragraph: (depth at start, depth at end)} for complex fields across paragraphs."""
    flags, depth = {}, 0
    for p in root.iter(q("p")):
        start = depth
        for fc in p.iter(q("fldChar")):
            t = fc.get(q("fldCharType"))
            depth = depth + 1 if t == "begin" else max(0, depth - 1) if t == "end" else depth
        flags[p] = (start, depth)
    return flags


def _ptext(p, flags):
    fs = FieldState(); fs.depth = flags[p][0]
    return "".join(run_text(r) for r in text_runs(p, fs))


def _truns(p, flags):
    fs = FieldState(); fs.depth = flags[p][0]
    return text_runs(p, fs)


def _mark_para(p, tag, ctx):
    """Mark the paragraph mark as inserted/deleted (w:pPr/w:rPr/w:ins|w:del, first in rPr)."""
    ppr = p.find(q("pPr"))
    if ppr is None:
        ppr = etree.Element(q("pPr")); p.insert(0, ppr)
    rpr = ppr.find(q("rPr"))
    if rpr is None:
        rpr = etree.Element(q("rPr"))
        nxt = next((c for c in ppr if c.tag in (q("sectPr"), q("pPrChange"))), None)
        (nxt.addprevious(rpr) if nxt is not None else ppr.append(rpr))
    rpr.insert(0, _rev(tag, ctx))


def _wrap_runs(container, tag, ctx):
    """Wrap every run of a paragraph (or row) in w:ins / w:del; deleted text becomes w:delText."""
    for r in list(container.iter(q("r"))):
        if r.getparent().tag in (q("ins"), q("del")):
            continue
        w = _rev(tag, ctx)
        r.addprevious(w); w.append(r)
        if tag == "del":
            for t in r.iter(q("t")):
                t.tag = q("delText")
            for t in r.iter(q("instrText")):
                t.tag = q("delInstrText")


def _foreign_copy(el, ctx):
    """Copy of an OLD block to insert as deleted into NEW: drop what refers to OLD's package
    (pictures, notes, comments, bookmarks, section breaks) so the result stays valid."""
    c = copy.deepcopy(el)
    drop = {q("bookmarkStart"), q("bookmarkEnd"), q("commentRangeStart"), q("commentRangeEnd"), q("sectPr"),
            q("proofErr"), q("permStart"), q("permEnd")}
    for x in [x for x in c.iter() if x.tag in drop]:
        x.getparent().remove(x)
    for r in list(c.iter(q("r"))):
        if any(k.tag in (q("drawing"), q("pict"), q("object"), q("footnoteReference"), q("endnoteReference"),
                         q("commentReference")) for k in r):
            r.getparent().remove(r); ctx["dropped"] += 1
    for x in c.iter():
        for a in [a for a in x.attrib if a.startswith(f"{{{R}}}")]:
            del x.attrib[a]
    return c


def _delete_copy_para(p_old, ctx):
    c = _foreign_copy(p_old, ctx)
    _wrap_runs(c, "del", ctx)
    _mark_para(c, "del", ctx)
    return c


def _row_text(tr):
    return "\t".join("".join(t.text or "" for t in tc.iter(q("t"))) for tc in tr.findall(q("tc")))


def _table_text(tbl):
    return "\n".join(_row_text(r) for r in tbl.iter(q("tr")))


def _mark_row(tr, tag, ctx):
    trpr = tr.find(q("trPr"))
    if trpr is None:
        trpr = etree.Element(q("trPr"))
        pre = tr.find(q("tblPrEx"))
        (pre.addnext(trpr) if pre is not None else tr.insert(0, trpr))
    nxt = trpr.find(q("trPrChange"))
    (nxt.addprevious(_rev(tag, ctx)) if nxt is not None else trpr.append(_rev(tag, ctx)))
    _wrap_runs(tr, tag, ctx)
    for p in tr.iter(q("p")):
        _mark_para(p, tag, ctx)


DIFF_TOKEN_RX = re.compile(r"\d+(?:[.,'  ]\d+)*|\w+|\s+|[^\w\s]")


def _diff_para(p_old, p_new, fo, fn, ctx):
    """Word-level tracked changes inside a paragraph pair (NEW is edited in place)."""
    import difflib
    a_txt, b_txt = _ptext(p_old, fo), _ptext(p_new, fn)
    if a_txt == b_txt:
        return
    ta, tb = DIFF_TOKEN_RX.findall(a_txt), DIFF_TOKEN_RX.findall(b_txt)
    ops = difflib.SequenceMatcher(None, ta, tb, autojunk=False).get_opcodes()
    # absorb whitespace-only equal stretches between two changes ("a b" -> "c d" is one change)
    merged = []
    for op in ops:
        if (merged and op[0] != "equal" and len(merged) >= 2 and merged[-1][0] == "equal"
                and merged[-2][0] != "equal" and all(t.isspace() for t in ta[merged[-1][1]:merged[-1][2]])):
            eq = merged.pop(); prev = merged.pop()
            op = ("replace", prev[1], op[2], prev[3], op[4])
        elif merged and op[0] != "equal" and merged[-1][0] != "equal":
            prev = merged.pop(); op = ("replace", prev[1], op[2], prev[3], op[4])
        merged.append(op)
    oa = [0]
    for t in ta:
        oa.append(oa[-1] + len(t))
    ob = [0]
    for t in tb:
        ob.append(ob[-1] + len(t))
    old_runs = _truns(p_old, fo)

    def old_fmt_run(pos):
        acc = 0
        for r in old_runs:
            L = len(run_text(r))
            if acc <= pos < acc + L:
                return r
            acc += L
        return old_runs[-1] if old_runs else None

    def cut(pos):
        """Make a run boundary at `pos`; return (run before, run after) among current runs."""
        runs = normalise(p_new, _truns(p_new, fn))
        acc, before = 0, None
        for r in runs:
            L = len(run_text(r))
            if acc == pos:
                return before, r
            if acc < pos < acc + L:
                if is_plain(r) and r.find(q("t")) is not None:
                    left, right = split_run(r, pos - acc)
                    return left, right
                return r, None   # unsplittable: put the change after it
            acc += L; before = r
        return before, None

    for tag, i1, i2, j1, j2 in merged:
        if tag == "equal":
            continue
        a0, a1, b0, b1 = oa[i1], oa[i2], ob[j1], ob[j2]
        before, after = cut(b0)
        if a1 > a0:
            d = _rev("del", ctx)
            r = make_run(old_fmt_run(a0) if old_runs else before, a_txt[a0:a1])
            for t in r.iter(q("t")):
                t.tag = q("delText")
            d.append(r)
            if after is not None:
                after.addprevious(d)
            elif before is not None:
                before.addnext(d)
            else:
                p_new.append(d)
        if b1 > b0:
            cut(b1)
            acc = 0
            for r in _truns(p_new, fn):
                L = len(run_text(r))
                if b0 <= acc and acc + L <= b1 and L and r.getparent().tag != q("ins"):
                    w = _rev("ins", ctx); r.addprevious(w); w.append(r)
                acc += L
    ctx["changed_paras"] += 1


def _similar(a, b):
    import difflib
    if not a and not b:
        return 1.0
    return difflib.SequenceMatcher(None, DIFF_TOKEN_RX.findall(a), DIFF_TOKEN_RX.findall(b), autojunk=False).ratio()


def _block_key(el, flags):
    if el.tag == q("tbl"):
        rows = el.findall(q("tr"))
        return ("tbl", _row_text(rows[0]) if rows else "")   # tables are matched by their first row
    if flags[el][0] or flags[el][1]:
        return ("fld",)   # part of a field that spans paragraphs (a TOC): never diffed
    return ("p", _ptext(el, flags))


def _diff_blocks(old_blocks, new_blocks, fo, fn, ctx, end_anchor):
    """Align two block lists (paragraphs, tables) and mark the differences in NEW."""
    import difflib
    ka = [_block_key(b, fo) for b in old_blocks]
    kb = [_block_key(b, fn) for b in new_blocks]

    def put_deleted(el, before_el):
        if before_el is not None:
            before_el.addprevious(el)
        else:
            end_anchor(el)

    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, ka, kb, autojunk=False).get_opcodes():
        if tag == "equal":
            for o, n in zip(old_blocks[i1:i2], new_blocks[j1:j2]):
                if o.tag == q("tbl"):
                    _diff_table(o, n, fo, fn, ctx)
            continue
        olds, news = list(range(i1, i2)), list(range(j1, j2))
        oi = 0
        for nj in news:
            n = new_blocks[nj]
            pair = None
            for k in range(oi, len(olds)):
                o = old_blocks[olds[k]]
                if o.tag != n.tag or ka[olds[k]][0] != kb[nj][0]:
                    continue
                if o.tag == q("tbl"):
                    if _similar(_table_text(o), _table_text(n)) >= 0.3:
                        pair = k; break
                    continue
                # one paragraph replaced by one is that paragraph edited; otherwise it must look alike
                if ka[olds[k]][0] == "fld" or len(olds) == len(news) == 1 or _similar(ka[olds[k]][1], kb[nj][1]) >= 0.5:
                    pair = k; break
            if pair is None:
                if kb[nj][0] != "fld":
                    if n.tag == q("tbl"):
                        for tr in n.findall(q("tr")):
                            _mark_row(tr, "ins", ctx)
                    else:
                        _wrap_runs(n, "ins", ctx); _mark_para(n, "ins", ctx)
                    ctx["inserted_blocks"] += 1
                continue
            for k in range(oi, pair):   # old blocks skipped over: deleted before this one
                _emit_deleted(old_blocks[olds[k]], ka[olds[k]], n, put_deleted, ctx)
            o = old_blocks[olds[pair]]
            if o.tag == q("tbl"):
                _diff_table(o, n, fo, fn, ctx)
            elif ka[olds[pair]][0] == "p":
                _diff_para(o, n, fo, fn, ctx)
            oi = pair + 1
        nxt = new_blocks[j2] if j2 < len(new_blocks) else None
        for k in range(oi, len(olds)):
            _emit_deleted(old_blocks[olds[k]], ka[olds[k]], nxt, put_deleted, ctx)


def _emit_deleted(o, key, before_el, put_deleted, ctx):
    if key[0] == "fld":
        return
    if o.tag == q("tbl"):
        c = _foreign_copy(o, ctx)
        for tr in c.findall(q("tr")):
            _mark_row(tr, "del", ctx)
        put_deleted(c, before_el)
    else:
        put_deleted(_delete_copy_para(o, ctx), before_el)
    ctx["deleted_blocks"] += 1


def _diff_table(t_old, t_new, fo, fn, ctx):
    """Rows aligned by text; rows with the same cells are diffed cell by cell, others are
    inserted / deleted as rows (never the whole table)."""
    import difflib
    ro, rn = t_old.findall(q("tr")), t_new.findall(q("tr"))
    ka, kb = [_row_text(r) for r in ro], [_row_text(r) for r in rn]
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, ka, kb, autojunk=False).get_opcodes():
        if tag == "equal":
            continue
        olds, oi = list(range(i1, i2)), 0
        for nj in range(j1, j2):
            n = rn[nj]; pair = None
            for k in range(oi, len(olds)):
                o = ro[olds[k]]
                if len(o.findall(q("tc"))) == len(n.findall(q("tc"))) and _similar(ka[olds[k]], kb[nj]) >= 0.4:
                    pair = k; break
            if pair is None:
                _mark_row(n, "ins", ctx); ctx["inserted_blocks"] += 1
                continue
            for k in range(oi, pair):
                c = _foreign_copy(ro[olds[k]], ctx); _mark_row(c, "del", ctx); n.addprevious(c); ctx["deleted_blocks"] += 1
            for co, cn in zip(ro[olds[pair]].findall(q("tc")), n.findall(q("tc"))):
                last = cn.findall(q("p"))[-1]
                _diff_blocks([b for b in co if b.tag in (q("p"), q("tbl"))], [b for b in cn if b.tag in (q("p"), q("tbl"))],
                             fo, fn, ctx, lambda el, last=last: last.addprevious(el))
            oi = pair + 1
        nxt = rn[j2] if j2 < len(rn) else None
        for k in range(oi, len(olds)):
            c = _foreign_copy(ro[olds[k]], ctx); _mark_row(c, "del", ctx)
            (nxt.addprevious(c) if nxt is not None else t_new.append(c)); ctx["deleted_blocks"] += 1


def view_words(root, view):
    """Words of the body text with every tracked change accepted ("accept") or rejected
    ("reject"); field codes and results are left out."""
    out, depth = [], 0
    for el in root.iter(q("t"), q("delText"), q("fldChar")):
        if el.tag == q("fldChar"):
            t = el.get(q("fldCharType"))
            depth = depth + 1 if t == "begin" else max(0, depth - 1) if t == "end" else depth
            continue
        if depth:
            continue
        anc, ins, dele = el.getparent(), False, False
        while anc is not None:
            ins |= anc.tag in (q("ins"), q("moveTo")); dele |= anc.tag in (q("del"), q("moveFrom"))
            if anc.tag == q("fldSimple"):
                break
            anc = anc.getparent()
        if anc is not None:
            continue
        if (view == "accept" and dele) or (view == "reject" and ins and el.tag == q("t")):
            continue
        out.append(el.text or "")
    return " ".join(out).split()


def cmd_diff(old, new, out, author, date):
    if Path(out).resolve() in (Path(old).resolve(), Path(new).resolve()):
        done(False, error="OUT must be a new file; never write over either version")
    _, po = load(old)
    names, pn = load(new)
    for name, parts in (("old", po), ("new", pn)):
        if any(True for _ in parts["word/document.xml"].iter(q("ins"), q("del"), q("moveFrom"), q("moveTo"))):
            done(False, error=f"the {name} version has tracked changes: accept or reject them first "
                              "(or compare the versions without them)", file=old if name == "old" else new)
    do, dn = po["word/document.xml"], pn["word/document.xml"]
    bo, bn = do.find(q("body")), dn.find(q("body"))
    fo, fn = _para_field_flags(do), _para_field_flags(dn)
    ctx = {"author": author, "date": date, "ids": Ids(pn), "dropped": 0, "changed_paras": 0,
           "inserted_blocks": 0, "deleted_blocks": 0}
    blocks = lambda b: [c for c in b if c.tag in (q("p"), q("tbl"))]
    sect = bn.find(q("sectPr"))
    end_anchor = (lambda el: sect.addprevious(el)) if sect is not None else (lambda el: bn.append(el))
    want_new, want_old = view_words(dn, "accept"), view_words(do, "accept")
    _diff_blocks(blocks(bo), blocks(bn), fo, fn, ctx, end_anchor)
    got_accept, got_reject = view_words(dn, "accept"), view_words(dn, "reject")
    hf = {}
    for n in sorted(set(po) | set(pn)):
        if re.match(r"word/(header|footer)\d*\.xml$", n):
            ta = " ".join(view_words(po[n], "accept")) if n in po else None
            tb = " ".join(view_words(pn[n], "accept")) if n in pn else None
            if ta != tb:
                hf[n] = {"old": (ta or "")[:120], "new": (tb or "")[:120]}
    PERSON["needed"] = author == EDITOR["name"] and ctx["changed_paras"] + ctx["inserted_blocks"] + ctx["deleted_blocks"] > 0
    save(new, out, {"word/document.xml": dn})
    ok = got_accept == want_new and got_reject == want_old
    done(ok, output=str(out), author=author, changed_paragraphs=ctx["changed_paras"],
         inserted_blocks=ctx["inserted_blocks"], deleted_blocks=ctx["deleted_blocks"],
         verified={"accept_all_gives_new": got_accept == want_new, "reject_all_gives_old": got_reject == want_old},
         **({"headers_footers_differ": hf} if hf else {}),
         **({"deleted_objects_not_shown": ctx["dropped"]} if ctx["dropped"] else {}),
         note="body text and tables compared; formatting-only changes, headers/footers, notes and comments are not marked")


def set_editor(doc, editor=None, no_touch=False):
    EDITOR["touch"] = not no_touch
    ident, src = oi.resolve(for_path=doc, doc=doc) if oi else (None, None)
    if editor:
        EDITOR.update(name=editor, source="--editor",
                      user_id=oi.user_id(ident) if ident and ident.get("name") == editor else "")
    elif ident:
        EDITOR.update(name=ident["name"], user_id=oi.user_id(ident), source=src)
    else:
        name = oi.git_global_name() if oi else ""
        EDITOR.update(name=name, source="git user.name" if name else "")
        EDITOR["warning"] = ("WARNING: no identity for this document's organisation (office-config identity learn): "
                             + (f"Last modified by = git user.name {name!r}, which the organisation's directory may not know"
                                if name else "Last modified by left as it was"))


def main(argv):
    import argparse
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    d = sub.add_parser("dump"); d.add_argument("file"); d.add_argument("--json", action="store_true")
    e = sub.add_parser("edit"); e.add_argument("file"); e.add_argument("edits"); e.add_argument("-o", "--output", required=True)
    e.add_argument("--track", action="store_true"); e.add_argument("--author")
    e.add_argument("--date", default=dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"))
    e.add_argument("--update-fields-on-open", action="store_true")
    x = sub.add_parser("export"); x.add_argument("file"); x.add_argument("-o", "--output", required=True)
    i = sub.add_parser("import"); i.add_argument("file"); i.add_argument("segments"); i.add_argument("-o", "--output", required=True)
    i.add_argument("--update-fields-on-open", action="store_true")
    f = sub.add_parser("diff"); f.add_argument("file", metavar="OLD"); f.add_argument("new", metavar="NEW")
    f.add_argument("-o", "--output", required=True); f.add_argument("--author")
    f.add_argument("--date", default=dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"))
    for sp in (e, i, f):
        sp.add_argument("--editor", help="Last modified by (default: your identity for the document)")
        sp.add_argument("--no-touch-props", action="store_true", help="leave Last modified by, date and revision")
    a = ap.parse_args(argv)
    if not zipfile.is_zipfile(a.file):
        done(False, error="not a .docx (zip) file", file=a.file)
    if a.cmd in ("edit", "import", "diff"):
        set_editor(a.new if a.cmd == "diff" else a.file, a.editor, a.no_touch_props)
        if a.cmd != "import" and not a.author:
            a.author = EDITOR["name"] or "Claude"
    if a.cmd == "dump":
        cmd_dump(a.file, a.json)
    elif a.cmd == "edit":
        cmd_edit(a.file, a.edits, a.output, a.track, a.author, a.date, a.update_fields_on_open)
    elif a.cmd == "diff":
        if not zipfile.is_zipfile(a.new):
            done(False, error="not a .docx (zip) file", file=a.new)
        cmd_diff(a.file, a.new, a.output, a.author, a.date)
    elif a.cmd == "export":
        cmd_export(a.file, a.output)
    else:
        cmd_import(a.file, a.segments, a.output, a.update_fields_on_open)


if __name__ == "__main__":
    main(sys.argv[1:])
