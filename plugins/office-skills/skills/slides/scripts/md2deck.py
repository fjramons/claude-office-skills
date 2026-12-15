# /// script
# requires-python = ">=3.10"
# dependencies = ["pillow>=10,<13", "pyyaml>=6,<7"]
# ///
"""md2deck - Markdown outline -> .pptx in one pass, with DeckCraft (headless, over MCP), on a
corporate template's layouts and master or on a DeckCraft theme.

Usage: md2deck.py IN.md -o OUT.pptx [--template T.pptx|.potx] [--theme NAME] [--author NAME]
                  [--keep-template-slides] [--preview PREVIEW.png] [--no-credits-slide]

Markdown (pandoc's slide conventions):
  front matter    title, subtitle, author, date (title slide); lang (es, en-GB…: proofing language
                  and credits title); transition (fade, push, morph…: every slide); incremental
                  (true: lists appear one item per click); slide_numbers (true/false);
                  section_slides (false: no divider slide for `#`)
  # Heading       a section and its divider slide, when the deck also uses `##`; else a slide
  ## Heading      a slide; `## Title {layout="Two Content" transition=push .incremental}`
  ---             a new slide without a title
  - item          bullets (nested lists indent); **bold** and *italic* are kept
  ![alt](img)     a picture (png, jpg, gif, svg), fitted; alt text is kept
  | table |       a table (first row is the header)
  ```chart        a chart: {type: column|bar|line|pie|…, title, categories: [..], series: {Name: [..]},
                  labels: false (values are shown on one-series charts by default), legend: b|r|null}
  ```diagram      a diagram drawn with shapes: {kind: process|timeline|list|cycle|stats, items: [..]};
                  stats = big-number tiles, items like `- "99,95 %": Availability`
  ::: notes       speaker notes
  :::: columns    two columns (::: column each)
Text with one picture, chart, table or diagram uses a two-content layout (text left); a
visual alone uses title-only. Images fetched with images.py carry their licence in
credits.json: md2deck adds it to the slide's notes and a credits slide at the end.

Corporate templates: layouts are chosen by role (cover, section divider, content, two content,
title only) from the template's own XML when its layouts have custom names and no OOXML type;
`layouts` in the result says which. A fixed text the template shows on every layout (a
classification such as "General") is filled on every slide (`labels_filled`); on a cover with
separate boxes, subtitle, author and date go one per box. Author and Last modified by are
--author or the front matter's author, else the user's identity for the document's organisation
(`office-config identity`), else blank: never the template's people.

Last line: RESULT_OK {json} or RESULT_ERROR {json}. Exit 0 / 1, 5 when DeckCraft is missing.
"""
import argparse
import json
import os
import re
import select
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path

import yaml
from PIL import Image

sys.dont_write_bytecode = True
HERE = Path(__file__).resolve().parent
PLUGIN = HERE.parents[2]
sys.path.insert(0, str(PLUGIN / "scripts" / "lib"))
import officeconfig as oc  # noqa: E402

CREDITS_TITLE = {"es": "Cr\u00e9ditos de las im\u00e1genes", "en": "Image credits", "fr": "Cr\u00e9dits des images",
                 "de": "Bildnachweise", "it": "Crediti delle immagini", "pt": "Cr\u00e9ditos das imagens",
                 "ca": "Cr\u00e8dits de les imatges", "gl": "Cr\u00e9ditos das imaxes", "eu": "Irudien kredituak"}
LANG_TAGS = {"es": "es-ES", "en": "en-US", "fr": "fr-FR", "de": "de-DE", "it": "it-IT", "pt": "pt-PT",
             "ca": "ca-ES", "gl": "gl-ES", "eu": "eu-ES"}
IMG_EXT = {".png", ".jpg", ".jpeg", ".gif", ".svg", ".bmp", ".tif", ".tiff", ".webp"}


def result(ok, **kw):
    print(("RESULT_OK " if ok else "RESULT_ERROR ") + json.dumps(kw, ensure_ascii=False))
    sys.exit(0 if ok else 1)


def warn(msg, warnings):
    warnings.append(msg)
    print(f"[md2deck] WARNING: {msg}", file=sys.stderr)


# ---------------------------------------------------------------- MCP client

class Deck:
    """Minimal MCP client for DeckCraft's stdio server (started through mcp-launch)."""

    def __init__(self, stage: Path):
        env = dict(os.environ, CLAUDE_PROJECT_DIR=str(stage), OFFICE_MCP_READ_ROOTS="", OFFICE_MCP_WRITE_ROOTS="")
        self.p = subprocess.Popen([sys.executable, "-I", str(PLUGIN / "scripts" / "mcp-launch"), "deckcraft"],
                                  stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                  text=True, cwd=stage, env=env)
        self.n = 0
        self._rpc("initialize", {"protocolVersion": "2025-06-18", "capabilities": {},
                                 "clientInfo": {"name": "md2deck", "version": "1"}})
        self.p.stdin.write(json.dumps({"jsonrpc": "2.0", "method": "notifications/initialized"}) + "\n")
        self.p.stdin.flush()

    def _rpc(self, method, params, timeout=180):
        self.n += 1
        self.p.stdin.write(json.dumps({"jsonrpc": "2.0", "id": self.n, "method": method, "params": params}) + "\n")
        self.p.stdin.flush()
        end = time.time() + timeout
        while time.time() < end:
            r, _, _ = select.select([self.p.stdout], [], [], 1)
            if not r:
                if self.p.poll() is not None:
                    break
                continue
            line = self.p.stdout.readline()
            if not line:
                break
            try:
                msg = json.loads(line)
            except ValueError:
                continue
            if msg.get("id") == self.n:
                if "error" in msg:
                    raise RuntimeError(f"{method}: {msg['error'].get('message', msg['error'])}")
                return msg.get("result")
        err = self.p.stderr.read() if self.p.poll() is not None else ""
        raise RuntimeError(f"DeckCraft did not answer {method}" + (f": {err.strip()[-400:]}" if err else ""))

    def tool(self, name, **args):
        res = self._rpc("tools/call", {"name": name, "arguments": args})
        texts = [c.get("text", "") for c in (res or {}).get("content", []) if c.get("type") == "text"]
        if (res or {}).get("isError"):
            raise RuntimeError(f"{name} {json.dumps(args, ensure_ascii=False)[:200]}: {' '.join(texts)[:400]}")
        raw = "\n".join(texts)
        try:
            return json.loads(raw) if raw else None
        except ValueError:
            return raw

    def cmd(self, command, **params):
        return self.tool("run_command", command=command, params=params)

    def close(self):
        try:
            self.p.stdin.close()
            self.p.wait(timeout=10)
        except Exception:
            self.p.kill()


# ---------------------------------------------------------------- Markdown -> slide model

def split_front_matter(text):
    m = re.match(r"^---\s*\n(.*?)\n(---|\.\.\.)\s*\n", text, re.S)
    if not m:
        return {}, text
    meta = yaml.safe_load(m.group(1)) or {}
    return (meta if isinstance(meta, dict) else {}), text[m.end():]


def inline_runs(inl, bold=False, italic=False):
    """pandoc inlines -> [(text, bold, italic)]"""
    out = []
    for x in inl:
        t, c = x["t"], x.get("c")
        if t == "Str":
            out.append((c, bold, italic))
        elif t in ("Space", "SoftBreak"):
            out.append((" ", bold, italic))
        elif t == "LineBreak":
            out.append(("\v", bold, italic))
        elif t == "Strong":
            out += inline_runs(c, True, italic)
        elif t == "Emph":
            out += inline_runs(c, bold, True)
        elif t in ("Underline", "Strikeout", "Superscript", "Subscript", "SmallCaps"):
            out += inline_runs(c, bold, italic)
        elif t == "Span":
            out += inline_runs(c[1], bold, italic)
        elif t == "Link":
            out += inline_runs(c[1], bold, italic)
        elif t == "Code":
            out.append((c[1], bold, italic))
        elif t == "Quoted":
            q = "“”" if c[0]["t"] == "DoubleQuote" else "‘’"
            out += [(q[0], bold, italic)] + inline_runs(c[1], bold, italic) + [(q[1], bold, italic)]
        elif t == "Math":
            out.append((c[1], bold, italic))
        elif t == "Image":
            pass
    return out


def plain_text(runs):
    return "".join(t for t, _, _ in runs)


def attr_of(a):
    ident, classes, kv = a
    return {"id": ident, "classes": classes, **{k: v for k, v in kv}}


def quote_diagram_items(text: str) -> tuple[str, int]:
    """Quote the list items of a diagram block that YAML rejects because of a second colon
    (`- 10 %: Cost cut: target`, `- "10 %": Cost cut: target`): the first ': ' (or the quoted key)
    splits value and caption, the rest stays in the caption. Items whose caption is already quoted
    or written as a YAML/JSON collection are left alone."""
    out, fixed = [], 0
    for line in text.splitlines():
        m = re.match(r"^(\s*-\s+)(.+?)\s*$", line)
        if m:
            body = m.group(2)
            q = re.match(r"""^("(?:[^"\\]|\\.)*"|'(?:[^']|'')*')\s*:\s+(.+)$""", body)
            if q:
                key, val = q.group(1), q.group(2)
            elif body[0] not in "[{" and body.count(": ") >= 2:
                k, _, val = body.partition(": ")
                key = json.dumps(k.strip(), ensure_ascii=False)
            else:
                key = val = None
            if key and ": " in val and val[0] not in "\"'[{":
                line = f"{m.group(1)}{key}: {json.dumps(val.strip(), ensure_ascii=False)}"
                fixed += 1
        out.append(line)
    return "\n".join(out), fixed


def table_rows(c):
    """pandoc 3 Table -> list of rows of cell text (header first)."""
    _, _, _, head, bodies, foot = c

    def rows_of(rows):
        out = []
        for row in rows:
            cells = row[1]
            out.append([plain_text(sum((blocks_runs(cell[4]) for cell in [ce]), [])) for ce in cells])
        return out
    rows = rows_of(head[1])
    for b in bodies:
        rows += rows_of(b[2]) + rows_of(b[3])
    rows += rows_of(foot[1])
    return rows


def blocks_runs(blocks):
    out = []
    for b in blocks:
        if b["t"] in ("Para", "Plain"):
            if out:
                out.append((" ", False, False))
            out += inline_runs(b["c"])
    return out


def image_of(block):
    """A block that is only a picture -> (src, alt) else None (pandoc 3 Figure or a Para)."""
    if block["t"] == "Figure":
        inner = [x for blk in block["c"][2] for x in (blk["c"] if blk["t"] in ("Plain", "Para") else [])]
        imgs = [x for x in inner if x["t"] == "Image"]
        if len(imgs) == 1:
            alt = plain_text(inline_runs(imgs[0]["c"][1])) or plain_text(blocks_runs(block["c"][1][1]))
            return imgs[0]["c"][2][0], alt
    if block["t"] in ("Para", "Plain"):
        xs = [x for x in block["c"] if x["t"] not in ("Space", "SoftBreak")]
        if len(xs) == 1 and xs[0]["t"] == "Image":
            return xs[0]["c"][2][0], plain_text(inline_runs(xs[0]["c"][1]))
    return None


def take_images(inl):
    """Split pictures out of a run of inlines (an image line right after a list item becomes
    part of that item in Markdown): -> (inlines without pictures, [(src, alt)])."""
    imgs = [(x["c"][2][0], plain_text(inline_runs(x["c"][1]))) for x in inl if x["t"] == "Image"]
    rest = [x for x in inl if x["t"] != "Image"]
    while rest and rest[-1]["t"] in ("Space", "SoftBreak", "LineBreak"):
        rest.pop()
    return rest, imgs


def items_of(blocks, warnings, incremental=False):
    """Blocks of a slide (or column) -> content items."""
    items = []
    for b in blocks:
        t, c = b["t"], b.get("c")
        img = image_of(b)
        if img:
            items.append({"k": "image", "src": img[0], "alt": img[1]})
        elif t in ("Para", "Plain"):
            inl, imgs = take_images(c)
            if inl:
                items.append({"k": "text", "paras": [(0, inline_runs(inl), False)]})
            items += [{"k": "image", "src": src, "alt": alt} for src, alt in imgs]
        elif t in ("BulletList", "OrderedList"):
            lst = c if t == "BulletList" else c[1]
            imgs = []
            items.append({"k": "text", "paras": list_paras(lst, 0, imgs), "bullets": True})
            items += [{"k": "image", "src": src, "alt": alt} for src, alt in imgs]
        elif t == "Header":
            items.append({"k": "text", "paras": [(0, inline_runs(c[2], bold=True), False)]})
        elif t == "Table":
            items.append({"k": "table", "rows": table_rows(c)})
        elif t == "CodeBlock":
            cls = c[0][1]
            if "chart" in cls or "diagram" in cls:
                try:
                    spec = yaml.safe_load(c[1]) or {}
                except yaml.YAMLError as e:
                    spec, fixed = None, 0
                    if "diagram" in cls:
                        text, fixed = quote_diagram_items(c[1])
                        try:
                            spec = (yaml.safe_load(text) or {}) if fixed else None
                        except yaml.YAMLError:
                            spec = None
                    if spec is None:
                        warn(f"{'chart' if 'chart' in cls else 'diagram'} block is not valid YAML/JSON: {e}", warnings)
                        continue
                    warn(f"diagram block: {fixed} item(s) with a second colon were quoted "
                         f"(the first ': ' splits value and caption); quote such items in the outline", warnings)
                items.append({"k": "chart" if "chart" in cls else "diagram", "spec": spec})
            else:
                items.append({"k": "text", "paras": [(0, [(line, False, False)], False) for line in c[1].splitlines()]})
        elif t == "BlockQuote":
            items += items_of(c, warnings)
        elif t == "Div":
            a = attr_of(c[0])
            if "notes" in a["classes"]:
                items.append({"k": "notes", "text": notes_text(c[1])})
            elif "columns" in a["classes"]:
                cols = [blk for blk in c[1] if blk["t"] == "Div" and "column" in attr_of(blk["c"][0])["classes"]]
                items.append({"k": "columns", "cols": [items_of(col["c"][1], warnings) for col in cols[:2]]})
                if len(cols) > 2:
                    warn("more than two columns: only the first two are used", warnings)
            elif "incremental" in a["classes"]:
                sub = items_of(c[1], warnings)
                for s in sub:
                    s["incremental"] = True
                items += sub
            elif "nonincremental" in a["classes"]:
                sub = items_of(c[1], warnings)
                for s in sub:
                    s["incremental"] = False
                items += sub
            else:
                items += items_of(c[1], warnings)
        elif t == "LineBlock":
            items.append({"k": "text", "paras": [(0, inline_runs(line), False) for line in c]})
    return items


def list_paras(lst, level, imgs=None):
    paras = []
    for item in lst:
        first = True
        for blk in item:
            if blk["t"] in ("Plain", "Para"):
                inl, found = take_images(blk["c"])
                if imgs is not None:
                    imgs += found
                if not inl:
                    continue
                if first:
                    paras.append((level, inline_runs(inl), True))
                    first = False
                else:   # a second paragraph of the same item: a line break
                    lvl, runs, b = paras[-1]
                    paras[-1] = (lvl, runs + [("\v", False, False)] + inline_runs(inl), b)
            elif blk["t"] in ("BulletList", "OrderedList"):
                paras += list_paras(blk["c"] if blk["t"] == "BulletList" else blk["c"][1], level + 1, imgs)
    return paras


def notes_text(blocks):
    lines = []
    for b in blocks:
        if b["t"] in ("Para", "Plain"):
            lines.append(plain_text(inline_runs(b["c"])))
        elif b["t"] in ("BulletList", "OrderedList"):
            lst = b["c"] if b["t"] == "BulletList" else b["c"][1]
            lines += ["• " + plain_text(r) for _, r, _ in list_paras(lst, 0)]
    return "\n".join(lines)


def build_model(md_text, warnings):
    meta, body = split_front_matter(md_text)
    ast = json.loads(subprocess.run(["pandoc", "-f", "markdown-implicit_figures+implicit_figures", "-t", "json"],
                                    input=body, capture_output=True, text=True, check=True).stdout)
    blocks = ast["blocks"]
    levels = sorted({b["c"][0] for b in blocks if b["t"] == "Header"})
    slide_level = 2 if 2 in levels and 1 in levels else (levels[0] if levels else 1)
    slides, cur = [], None
    for b in blocks:
        if b["t"] == "Header" and b["c"][0] <= slide_level:
            lvl, attr, inl = b["c"]
            a = attr_of(attr)
            kind = "section" if lvl < slide_level else "content"
            cur = {"kind": kind, "title": plain_text(inline_runs(inl)).strip(), "attr": a, "blocks": []}
            slides.append(cur)
        elif b["t"] == "HorizontalRule":
            cur = {"kind": "content", "title": "", "attr": attr_of(["", [], []]), "blocks": []}
            slides.append(cur)
        else:
            if cur is None:
                warn("text before the first heading is not on any slide (put it under a heading)", warnings)
                continue
            cur["blocks"].append(b)
    for s in slides:
        s["items"] = items_of(s.pop("blocks"), warnings)
    return meta, slides


# ---------------------------------------------------------------- layout and placing

def fit_box(img_wh, box):
    x, y, w, h = box
    iw, ih = img_wh
    if not iw or not ih:
        return box
    s = min(w / iw, h / ih)
    nw, nh = iw * s, ih * s
    return [round(x + (w - nw) / 2, 2), round(y + (h - nh) / 2, 2), round(nw, 2), round(nh, 2)]


def image_size(path: Path):
    if path.suffix.lower() == ".svg":
        txt = path.read_text(encoding="utf-8", errors="replace")[:4000]
        vb = re.search(r'viewBox="\s*[-\d.]+[\s,]+[-\d.]+[\s,]+([\d.]+)[\s,]+([\d.]+)', txt)
        if vb:
            return float(vb.group(1)), float(vb.group(2))
        w, h = re.search(r'\swidth="([\d.]+)', txt), re.search(r'\sheight="([\d.]+)', txt)
        return (float(w.group(1)), float(h.group(1))) if w and h else (1, 1)
    with Image.open(path) as im:
        return im.size


def placeholders(info):
    """{kind: [shape]} of a slide.inspect answer, in order."""
    out = {}
    for sh in info.get("shapes", []):
        if sh.get("kind") == "placeholder":
            out.setdefault(sh.get("placeholder"), []).append(sh)
    return out


BODY_KINDS = ("body", "obj", "subTitle", None)


def body_phs(info):
    phs = placeholders(info)
    return [sh for k in BODY_KINDS for sh in phs.get(k, [])]


def title_ph(info):
    phs = placeholders(info)
    return (phs.get("title") or phs.get("ctrTitle") or [None])[0]


class Builder:
    def __init__(self, deck, stage, md_dir, meta, warnings, tinfo=None):
        self.d, self.stage, self.md_dir, self.meta, self.w = deck, stage, md_dir, meta, warnings
        self.t = tinfo             # TemplateInfo of a corporate template, else None (DeckCraft theme)
        self.roles = dict(GENERIC)
        if tinfo:
            self.roles.update(tinfo.roles())
        self.n_img = 0
        self.credits = []          # (title, creator, license, url)
        self.content_box = None
        self.slide = -1
        self.labels_filled = set()
        size = self.d.tool("inspect_document")["slideSize"]
        self.slide_area = size[0] * size[1]
        self.stats = {"slides": 0, "pictures": 0, "charts": 0, "tables": 0, "diagrams": 0, "notes": 0, "animations": 0}

    def L(self, role):
        """The layout for a role; a role the template lacks falls back to a title-only slide (the
        content then goes in text boxes over the content area)."""
        lay = self.roles.get(role)
        if lay:
            return lay
        for alt in {"content": ("titleOnly",), "two": ("titleOnly",), "section": ("titleOnly", "title"),
                    "title": ("section", "titleOnly")}.get(role, ()):
            if self.roles.get(alt):
                return self.roles[alt]
        raise RuntimeError(f"the template has no layout usable as {role!r} (layouts: "
                           f"{', '.join(l['name'] for l in self.t.layouts) if self.t else '?'}); name one with {{layout=...}}")

    def layouts_report(self):
        return {k: v for k, v in self.roles.items()} if self.t else None

    def phs_of(self, info):
        """Body-like placeholders of a slide split into (labels, subtitle, big, small): labels are the
        template's fixed texts (filled, never removed); big ones hold content; small ones (footnotes,
        team, date...) are filled only on the title slide."""
        labels, sub, big, small = [], [], [], []
        for sh in body_phs(info):
            text = self.t.label_at(info.get("layout"), sh.get("box")) if self.t else None
            if text:
                labels.append((sh, text))
            elif sh.get("placeholder") == "subTitle":
                sub.append(sh)
            elif sh.get("box") and sh["box"][2] * sh["box"][3] >= 0.06 * self.slide_area:
                big.append(sh)
            else:
                small.append(sh)
        order = lambda sh: (round(sh["box"][1]), sh["box"][0]) if sh.get("box") else (0, 0)
        return labels, sub, sorted(big, key=order), sorted(small, key=order)

    def fill_labels(self, labels):
        for sh, text in labels:
            self.set_text(sh["id"], [(0, [(text, False, False)], False)], bullets=False)
            self.labels_filled.add(text)

    def check_title(self, info, title):
        """A title longer than its placeholder holds runs into the content below on templates whose
        title box is one line high and does not shrink text."""
        t = title_ph(info)
        if not (self.t and t and t.get("box") and title):
            return
        size, caps = self.t.title_style(info.get("layout"))
        per_line = max(1, int(t["box"][2] / (size * (0.6 if caps else 0.5))))
        need = -(-len(title) // per_line)
        fits = max(1, int(t["box"][3] / (size * 1.1)))
        if need > fits:
            warn(f"slide {title!r}: the title may need {need} lines but its box holds {fits} at {size:g} pt: "
                 f"it can run into the content; shorten it (about {per_line * fits} characters fit)", self.w)

    # -- helpers
    def new_slide(self, layout, title="", body=""):
        args = {"layout": layout}
        if title:
            args["title"] = title
        if body:
            args["body"] = body
        try:
            r = self.d.cmd("slide.new", **args)
        except RuntimeError as e:
            if "layout" in str(e).lower():
                lay = [x["name"] for x in self.d.tool("inspect_document")["layouts"]]
                raise RuntimeError(f"layout {layout!r} not found; the template has: {', '.join(lay)}")
            raise
        self.slide = r["index"]
        self.stats["slides"] += 1
        return self.d.tool("inspect_slide", index=self.slide)

    def area(self):
        """The content area: the body placeholder of a title-and-content slide (from the template's
        XML when md2deck chose the layouts itself; under the title of a title-only layout when the
        template has no title-and-content layout)."""
        if self.content_box is None and self.t and self.roles["content"] != GENERIC["content"]:
            self.content_box = self.t.content_box(self.L("content"))
        if self.content_box is None:
            r = self.d.cmd("slide.new", layout=self.L("content"))
            info = self.d.tool("inspect_slide", index=r["index"])
            b = body_phs(info)
            size = self.d.tool("inspect_document")["slideSize"]
            self.content_box = b[0]["box"] if b else [size[0] * .06, size[1] * .22, size[0] * .88, size[1] * .68]
            self.d.cmd("slide.delete", index=r["index"])
            if self.slide >= 0:
                self.d.cmd("slide.go", index=self.slide)
        return self.content_box

    def stage_image(self, src):
        p = Path(src)
        if not p.is_absolute():
            p = (self.md_dir / p)
        p = p.resolve()
        if not p.is_file():
            raise RuntimeError(f"image not found: {src}")
        if p.suffix.lower() not in IMG_EXT:
            raise RuntimeError(f"not an image type DeckCraft can insert: {src}")
        self.n_img += 1
        dst = self.stage / f"img{self.n_img:03d}{p.suffix.lower()}"
        shutil.copyfile(p, dst)
        cr = credit_for(p)
        return dst, cr

    def set_text(self, shape_id, paras, bullets=True, box=None):
        """Text of a placeholder or text box: one paragraph per item, tabs for levels, then bold and
        italic applied by character range. A text box (box given) gets bullets and a size that fits,
        which a placeholder would take from the template."""
        text = "\n".join("\t" * lvl + plain_text(runs) for lvl, runs, _ in paras)
        self.d.cmd("text.set", id=shape_id, text=text)
        if box:
            self.d.cmd("edit.select", ids=[shape_id])
            self.d.cmd("format.size", size=fit_pt("\n".join(plain_text(r) for _, r, _ in paras), box[2], box[3], lo=14, hi=24))
            if bullets:
                self.d.cmd("format.bullets", on=True)
        spans = []
        for p_i, (lvl, runs, _) in enumerate(paras):
            pos = 0
            for t, b, i in runs:
                if b or i:
                    spans.append((p_i, pos, pos + len(t), b, i))
                pos += len(t)
        plain = [p_i for p_i, (_, runs, is_item) in enumerate(paras) if not is_item] if bullets else []
        if spans or plain:
            self.d.cmd("text.edit", id=shape_id)
            for p_i, a, z, b, i in spans:
                self.d.cmd("text.select", anchor=[p_i, a], caret=[p_i, z])
                if b:
                    self.d.cmd("format.bold", on=True)
                if i:
                    self.d.cmd("format.italic", on=True)
            for p_i in plain:   # a paragraph among list items: no bullet
                self.d.cmd("text.select", anchor=[p_i, 0], caret=[p_i, len(plain_text(paras[p_i][1]))])
                self.d.cmd("format.bullets", on=False)
            self.d.cmd("text.exit")
        if not bullets:
            self.d.cmd("edit.select", ids=[shape_id])
            self.d.cmd("format.bullets", on=False)

    def place_visual(self, item, box, notes):
        k = item["k"]
        if k == "image":
            path, cr = self.stage_image(item["src"])
            rect = fit_box(image_size(path), box)
            r = self.d.cmd("insert.picture", path=str(path), rect=rect)
            if item.get("alt"):
                self.d.cmd("shape.altText", text=item["alt"], ids=[r["id"]])
            if cr:
                self.credits.append(cr)
                notes.append(credit_line(cr))
            self.stats["pictures"] += 1
        elif k == "chart":
            s = item["spec"]
            series = s.get("series") or {}
            if isinstance(series, dict):
                series = [{"name": str(n), "values": [float(v) for v in vals]} for n, vals in series.items()]
            cats = [str(c) for c in (s.get("categories") or [])]
            r = self.d.cmd("insert.chart", type=str(s.get("type", "column")), rect=box, categories=cats, series=series)
            opts = {"id": r["id"], "title": s.get("title")}
            ctype = str(s.get("type", "column"))
            single = len(series) == 1
            # readable by default: values on the bars/slices, no gridlines then, no legend for one series
            labels = s.get("labels", single and ctype in ("column", "bar", "pie", "doughnut", "line"))
            opts["dataLabels"] = bool(labels)
            if labels and ctype not in ("pie", "doughnut"):
                opts["gridlines"] = False
            if "legend" in s:
                opts["legend"] = s["legend"]
            elif single and ctype not in ("pie", "doughnut"):
                opts["legend"] = None
            self.d.cmd("chart.options", **opts)
            self.stats["charts"] += 1
        elif k == "diagram":
            self.draw_diagram(item["spec"], box)
            self.stats["diagrams"] += 1
        elif k == "table":
            rows = item["rows"]
            if not rows:
                return
            ncol = max(len(r) for r in rows)
            h = min(box[3], 30 * len(rows))
            r = self.d.cmd("insert.table", rows=len(rows), cols=ncol, rect=[box[0], box[1], box[2], h])
            for ri, row in enumerate(rows):
                for ci, txt in enumerate(row):
                    if txt:
                        self.d.cmd("text.set", id=r["id"], cell=[ri, ci], text=txt)
            self.stats["tables"] += 1

    def draw_diagram(self, spec, box):
        """process | timeline | list | cycle | stats, drawn with native shapes (editable, filled with
        the theme's accent colours). DeckCraft's SmartArt is not used: ONLYOFFICE cannot open it."""
        import math
        kind = str(spec.get("kind", "process")).lower()
        labels = []
        for it in spec.get("items") or []:
            if isinstance(it, dict):
                for k2, v in it.items():
                    v = v if isinstance(v, list) else ([v] if v not in (None, "") else [])
                    labels.append(str(k2) + ("\n" + "\n".join(map(str, v)) if v else ""))
            else:
                labels.append(str(it))
        n = len(labels)
        if not n:
            return
        kinds = ("process", "timeline", "list", "cycle", "stats")
        if kind not in kinds:
            warn(f"diagram kind {kind!r} is drawn as a process (kinds: {', '.join(kinds)})", self.w)
            kind = "process"
        x, y, w, h = box
        ids = []

        def shape(preset, rx, ry, rw, rh, text="", fill="accent1", line="none"):
            args = dict(preset=preset, x=round(rx, 2), y=round(ry, 2), w=round(rw, 2), h=round(rh, 2), text=text)
            if fill != "none":
                args["fill"] = fill
            if line == "none":
                args["line"] = "none"
            r = self.d.tool("add_shape", **args)
            sid = r["id"]
            if fill == "none":   # DeckCraft 0.20 takes "no fill" only through shape.fill
                self.d.cmd("shape.fill", none=True, ids=[sid])
            if line not in ("none", None):
                self.d.cmd("shape.line", color=line, width=2, ids=[sid])
            ids.append(sid)
            return sid

        def size_text(sid, rh, rw, text, hi=28):
            self.d.cmd("edit.select", ids=[sid])
            self.d.cmd("format.size", size=fit_pt(text, rw, rh, hi=hi))

        if kind == "process":
            iw = w / (n + (n - 1) * 0.3)
            gap = iw * 0.3
            ih = min(h, iw * 0.8)
            top = y + (h - ih) / 2
            for i, t in enumerate(labels):
                sx = x + i * (iw + gap)
                sid = shape("roundRect", sx, top, iw, ih, t, fill=f"accent{1 + i % 6}")
                size_text(sid, ih, iw, t)
                if i < n - 1:
                    shape("rightArrow", sx + iw + gap * 0.15, top + ih * 0.38, gap * 0.7, ih * 0.24, fill="accent1")
        elif kind == "list":
            gap = 8
            ih = min(70, (h - gap * (n - 1)) / n)
            top = y + (h - (ih * n + gap * (n - 1))) / 2
            for i, t in enumerate(labels):
                sid = shape("roundRect", x, top + i * (ih + gap), w, ih, t, fill=f"accent{1 + i % 6}")
                size_text(sid, ih, w, t)
        elif kind == "timeline":
            mid = y + h / 2
            shape("rect", x, mid - 2, w, 4, fill="accent1")
            step = w / n
            th = min(h / 2 - 20, 100)
            for i, t in enumerate(labels):
                cx = x + step * (i + 0.5)
                shape("ellipse", cx - 10, mid - 10, 20, 20, fill=f"accent{1 + i % 6}")
                ty = mid - 18 - th if i % 2 == 0 else mid + 18
                sid = shape("rect", cx - step / 2 + 4, ty, step - 8, th, t, fill="none")
                size_text(sid, th, step - 8, t, hi=22)
                self.d.cmd("format.color", color="tx1")
        elif kind == "cycle":
            cx, cy = x + w / 2, y + h / 2
            rad = min(w, h) / 2 - 10
            iw = min(170, 2 * rad * math.sin(math.pi / max(n, 3)) * 0.85)
            ih = iw * 0.55
            shape("ellipse", cx - rad + iw * 0.25, cy - rad + ih * 0.5, 2 * rad - iw * 0.5, 2 * rad - ih, fill="none", line="accent1")
            for i, t in enumerate(labels):
                ang = -math.pi / 2 + 2 * math.pi * i / n
                bx = cx + (rad - iw * 0.25) * math.cos(ang) - iw / 2
                by = cy + (rad - ih * 0.5) * math.sin(ang) - ih / 2
                sid = shape("roundRect", bx, by, iw, ih, t, fill=f"accent{1 + i % 6}")
                size_text(sid, ih, iw, t)
        elif kind == "stats":
            per_row = n if n <= 4 else math.ceil(n / 2)
            rows = math.ceil(n / per_row)
            gap = 14
            tw = (w - gap * (per_row - 1)) / per_row
            thh = min((h - gap * (rows - 1)) / rows, tw * 0.85)
            top = y + (h - (thh * rows + gap * (rows - 1))) / 2
            for i, t in enumerate(labels):
                r_, c_ = divmod(i, per_row)
                acc = f"accent{1 + i % 6}"
                value, _, caption = t.partition("\n")
                sid = shape("roundRect", x + c_ * (tw + gap), top + r_ * (thh + gap), tw, thh, t, fill=acc)
                self.d.cmd("shape.fill", color=acc, transparency=0.85, ids=[sid])
                vpt = fit_pt(value, tw * 0.9, thh * 0.5, lo=20, hi=54)
                cpt = fit_pt(caption, tw * 0.9, thh * 0.35, lo=11, hi=20) if caption else 0
                self.d.cmd("text.edit", id=sid)
                self.d.cmd("text.select", anchor=[0, 0], caret=[0, len(value)])
                self.d.cmd("format.size", size=vpt)
                self.d.cmd("format.bold", on=True)
                self.d.cmd("format.color", color=acc)
                cl = caption.split("\n")
                if caption:
                    self.d.cmd("text.select", anchor=[1, 0], caret=[len(cl), len(cl[-1])])
                    self.d.cmd("format.size", size=cpt)
                    self.d.cmd("format.color", color="tx1")
                self.d.cmd("text.exit")
        if ids:
            self.d.cmd("edit.select", ids=ids)

    # -- slides
    def title_slide(self):
        m = self.meta
        title = str(m.get("title") or "").strip()
        if not title:
            return
        sub = [str(m[k]).strip() for k in ("subtitle", "author", "date") if m.get(k)]
        if isinstance(m.get("author"), list):
            sub = [str(m.get("subtitle") or "")] + [", ".join(map(str, m["author"]))] + [str(m.get("date") or "")]
            sub = [s for s in sub if s]
        info = self.new_slide(self.L("title"), title=title)
        labels, subs, big, small = self.phs_of(info)
        self.fill_labels(labels)
        slots = subs + big + small
        if self.t and subs and len(slots) > 1 and sub:
            # a corporate cover with its own boxes for subtitle, author/team and date: one each, in
            # reading order after the subtitle; what does not fit stacks in the last one
            fields = [str(m.get("subtitle") or "").strip()] if m.get("subtitle") else [""]
            fields += [s for s in sub if s not in fields]
            used = []
            for i, sh in enumerate(slots):
                if i >= len(fields):
                    break
                rest = fields[i:] if i == len(slots) - 1 else [fields[i]]
                rest = [x for x in rest if x]
                if rest:
                    self.set_text(sh["id"], [(0, [(x, False, False)], False) for x in rest], bullets=False)
                    used.append(sh["id"])
            for sh in slots:
                if sh["id"] not in used:
                    self.d.cmd("edit.delete", ids=[sh["id"]])
        else:
            if sub and slots:
                self.set_text(slots[0]["id"], [(0, [(s, False, False)], False) for s in sub], bullets=False)
            elif sub:
                warn("the title layout has no subtitle placeholder: subtitle, author and date left out", self.w)
            for extra in slots[1 if sub else 0:]:
                self.d.cmd("edit.delete", ids=[extra["id"]])
        self.finish({"attr": {}}, info, [])

    def section_slide(self, s, with_slide):
        self.d.cmd("section.add", name=s["title"] or "…", at=self.slide + 1)
        if not with_slide:
            return
        info = self.new_slide(s["attr"].get("layout") or self.L("section"), title=s["title"])
        texts = [it for it in s["items"] if it["k"] == "text"]
        labels, subs, big, small = self.phs_of(info)
        self.fill_labels(labels)
        b = subs + big + small
        if texts and b:
            self.set_text(b[0]["id"], [p for it in texts for p in it["paras"]], bullets=False)
            b = b[1:]
        for extra in b:
            self.d.cmd("edit.delete", ids=[extra["id"]])
        self.finish(s, info, [n["text"] for n in s["items"] if n["k"] == "notes"])

    def content_slide(self, s):
        items = [it for it in s["items"] if it["k"] != "notes"]
        notes = [it["text"] for it in s["items"] if it["k"] == "notes"]
        cols = next((it for it in items if it["k"] == "columns"), None)
        texts = [it for it in items if it["k"] == "text"]
        visuals = [it for it in items if it["k"] in ("image", "chart", "table", "diagram")]
        layout = s["attr"].get("layout")
        if cols:
            groups = cols["cols"] + [[]] * (2 - len(cols["cols"]))
            if texts or visuals:
                warn(f"slide {s['title']!r}: content outside the columns is left out", self.w)
            layout = layout or self.L("two")
        elif texts and visuals:
            groups = [texts, visuals]
            layout = layout or self.L("two")
        elif visuals:
            groups = [visuals]
            layout = layout or self.L("titleOnly")
        elif texts:
            groups = [texts]
            layout = layout or self.L("content")
        else:
            groups = []
            layout = layout or self.L("titleOnly")
        info = self.new_slide(layout, title=s["title"])
        if not s["title"]:
            t = title_ph(info)
            if t:
                self.d.cmd("edit.delete", ids=[t["id"]])
        else:
            self.check_title(info, s["title"])
        labels, subs, big, small = self.phs_of(info)
        self.fill_labels(labels)
        # content goes in the big placeholders only (small ones are footnotes, column headings...)
        bodies = big if self.t else body_phs(info)
        if not self.t:
            subs, small = [], []
        if layout in ("titleOnly", self.roles.get("titleOnly")) or (not bodies and groups) or (
                self.t and len(groups) > len(bodies) and len(groups) > 1):
            area = self.area()
            boxes = [area] if len(groups) <= 1 else [[area[0], area[1], area[2] / 2 - 6, area[3]],
                                                      [area[0] + area[2] / 2 + 6, area[1], area[2] / 2 - 6, area[3]]]
            slots = [(None, bx) for bx in boxes]
        else:
            slots = [(b["id"], b["box"]) for b in bodies]
        anim_ids = []
        incremental = s["attr"].get("classes") and "incremental" in s["attr"]["classes"]
        incremental = incremental or (self.meta.get("incremental") is True)
        used = set()
        for gi, group in enumerate(groups):
            if gi >= len(slots):
                warn(f"slide {s['title']!r}: layout {layout!r} has fewer content areas than the slide needs", self.w)
                break
            ph_id, box = slots[gi]
            gtexts = [it for it in group if it["k"] == "text"]
            gvis = [it for it in group if it["k"] in ("image", "chart", "table", "diagram")]
            if gtexts:
                paras = [p for it in gtexts for p in it["paras"]]
                bullets = any(it.get("bullets") for it in gtexts)
                tbox = None
                if ph_id is None:
                    r = self.d.cmd("insert.textBox", rect=box)
                    ph_id, tbox = r["id"], box
                self.set_text(ph_id, paras, bullets=bullets, box=tbox)
                used.add(ph_id)
                inc = any(it.get("incremental") for it in gtexts) or (incremental and not any(it.get("incremental") is False for it in gtexts))
                if inc and len(paras) > 1:
                    anim_ids.append(ph_id)
                nlines = sum(1 + len(plain_text(r)) // 70 for _, r, _ in paras)
                if nlines > 9:
                    warn(f"slide {s['title']!r}: {nlines} lines of text may not fit; split it or move detail to the notes", self.w)
                if gvis:
                    warn(f"slide {s['title']!r}: text and a visual share one column; the visual is left out", self.w)
            elif gvis:
                if ph_id is not None:
                    self.d.cmd("edit.delete", ids=[ph_id])
                if len(gvis) == 1:
                    self.place_visual(gvis[0], box, notes)
                else:   # several visuals side by side
                    w = (box[2] - 12 * (len(gvis) - 1)) / len(gvis)
                    for k, v in enumerate(gvis):
                        self.place_visual(v, [box[0] + k * (w + 12), box[1], w, box[3]], notes)
        for b in bodies + subs + small:   # empty placeholders show "Click to add text" in the editor
            if b["id"] not in used and all(b["id"] != sl[0] for sl in slots[:len(groups)]):
                self.d.cmd("edit.delete", ids=[b["id"]])
        for sid in anim_ids:
            self.d.cmd("animation.add", ids=[sid], effect="fade", start="onClick")
            a = self.d.cmd("animation.get", slide=self.slide)
            self.d.cmd("animation.options", index=len(a) - 1, textBuild="byParagraph")
            self.stats["animations"] += 1
        self.finish(s, info, notes)

    def finish(self, s, info, notes):
        if notes:
            self.d.cmd("slide.notes", index=self.slide, text="\n".join(notes))
            self.stats["notes"] += 1
        tr = s["attr"].get("transition") or self.meta.get("transition")
        if tr:
            self.d.cmd("transition.set", kind=str(tr), index=self.slide)

    def credits_slide(self):
        if not self.credits:
            return
        lang = str(self.meta.get("lang") or "en").split("-")[0].lower()
        seen, paras = set(), []
        for cr in self.credits:
            line = credit_line(cr)
            if line not in seen:
                seen.add(line)
                paras.append((0, [(line, False, False)], True))
        info = self.new_slide(self.L("content"), title=CREDITS_TITLE.get(lang, CREDITS_TITLE["en"]))
        labels, subs, big, small = self.phs_of(info) if self.t else ([], [], body_phs(info), [])
        self.fill_labels(labels)
        if big:
            target = big[0]["id"]
        else:   # a title-only fallback: a text box over the content area
            target = self.d.cmd("insert.textBox", rect=self.area())["id"]
        self.set_text(target, paras)
        self.d.cmd("edit.select", ids=[target])
        self.d.cmd("format.size", size=14)
        for sh in subs + big[1:] + small:
            self.d.cmd("edit.delete", ids=[sh["id"]])


def fit_pt(text, w, h, lo=11, hi=28):
    """Largest font size (pt) at which text, wrapped at word boundaries, fits a w x h box."""
    lines = text.split("\n") or [""]
    longest_word = max((len(wd) for ln in lines for wd in ln.split()), default=1)
    for pt in range(hi, lo - 1, -1):
        cw = pt * 0.55                      # average glyph width
        if longest_word * cw > w * 0.92:
            continue
        per = max(1, int(w * 0.92 / cw))
        need = sum(max(1, -(-len(ln) // per)) for ln in lines)
        if need * pt * 1.25 <= h * 0.9:
            return pt
    return lo


def credit_for(img: Path):
    """Licence record written by images.py fetch (credits.json next to the image)."""
    f = img.parent / "credits.json"
    if not f.is_file():
        return None
    try:
        d = json.loads(f.read_text(encoding="utf-8"))
    except ValueError:
        return None
    return d.get(img.name)


def credit_line(cr):
    parts = [f"«{cr.get('title') or 'untitled'}»"]
    if cr.get("creator"):
        parts.append(cr["creator"])
    lic = cr.get("license") or ""
    parts.append(lic)
    line = " — ".join(p for p in parts if p)
    if cr.get("source_page"):
        line += f" ({cr['source_page']})"
    return line


def zread(z: zipfile.ZipFile, name: str):
    """Read a zip member even when its stored CRC is wrong (corporate templates sometimes carry one
    damaged entry, typically a picture, that PowerPoint and DeckCraft open anyway).
    -> (bytes, crc_was_bad)"""
    try:
        return z.read(name), False
    except zipfile.BadZipFile:
        with z.open(name) as f:
            f._expected_crc = None          # read the bytes as stored; the copy gets a correct CRC
            return f.read(), True


def norm_template(tpl: Path, dst: Path):
    """Copy the template for DeckCraft: .potx/.potm -> .pptx (only the main part's content type
    changes), every entry rewritten so a wrong CRC in the original is repaired.
    -> names of the entries whose CRC was wrong."""
    repaired = []
    with zipfile.ZipFile(tpl) as zi, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            data, bad = zread(zi, it.filename)
            if bad:
                repaired.append(it.filename)
            if it.filename == "[Content_Types].xml":
                data = re.sub(rb"presentationml\.template\.main\+xml|ms-powerpoint\.template\.macroEnabled\.main\+xml",
                              b"presentationml.presentation.main+xml", data)
            zo.writestr(it, data)
    return repaired


# ---------------------------------------------------------------- corporate templates

EMU_PT = 12700
BODYISH = ("body", "obj", "subTitle", None)
ROLE_TYPES = {"title": "title", "section": "secHead", "content": "obj", "two": "twoObj", "titleOnly": "titleOnly"}
GENERIC = {"title": "title", "section": "sectionHeader", "content": "titleAndContent", "two": "twoContent",
           "titleOnly": "titleOnly"}
ROLE_HINT = {"title": r"cover|title|portada|t[i\u00ed]tulo|titel|titre", "section": r"section|divider|header|break|secci",
             "content": r"content|text|contenido|inhalt|contenu", "two": r"two|2|column|dos|zwei|deux",
             "titleOnly": r"title ?only|titleonly|solo|nur|seul"}


def font_installed(name: str):
    """Is a font installed, by family, full or PostScript name? None when fontconfig is missing.
    (DeckCraft reports a theme font such as 'CorpSans-Regular', a PostScript name, as missing
    even when its family is installed.)"""
    if not shutil.which("fc-list"):
        return None
    for key in ("family", "fullname", "postscriptname"):
        r = subprocess.run(["fc-list", f":{key}={name}", "family"], capture_output=True, text=True)
        if r.stdout.strip():
            return True
    return False


class TemplateInfo:
    """What the template's own XML says about its layouts: names, OOXML types, placeholders (kind,
    box in points, prompt text), title style, fonts. DeckCraft reports layout names only; templates
    made in-house often have custom layouts with no type, so md2deck reads the roles from the XML."""

    def __init__(self, path: Path):
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            rd = lambda n: zread(z, n)[0].decode("utf-8", "replace")
            pres = rd("ppt/presentation.xml")
            m = re.search(r'<p:sldSz[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"', pres)
            self.size = (int(m.group(1)) / EMU_PT, int(m.group(2)) / EMU_PT) if m else (960.0, 540.0)
            masters = sorted(n for n in names if re.fullmatch(r"ppt/slideMasters/slideMaster\d+\.xml", n))
            self.master = rd(masters[0]) if masters else ""
            self.master_boxes = {}
            for sp in re.findall(r"<p:sp>.*?</p:sp>", self.master, re.S):
                ph = self._ph(sp)
                if ph and ph["box"]:
                    self.master_boxes.setdefault(ph["type"], ph["box"])
            lay_files = sorted((n for n in names if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", n)),
                               key=lambda n: int(re.findall(r"\d+", n)[-1]))
            self.layouts = []
            for n in lay_files:
                x = rd(n)
                nm = re.search(r'<p:cSld[^>]*\bname="([^"]*)"', x)
                ty = re.search(r'<p:sldLayout\b[^>]*\btype="([^"]+)"', x)
                phs = [p for p in (self._ph(sp) for sp in re.findall(r"<p:(?:sp|pic)>.*?</p:(?:sp|pic)>", x, re.S)) if p]
                for p in phs:
                    if not p["box"]:
                        p["box"] = self.master_boxes.get(p["type"]) or self.master_boxes.get(
                            {"ctrTitle": "title", "subTitle": "body", "obj": "body", None: "body"}.get(p["type"], ""))
                self.layouts.append({"name": nm.group(1) if nm else n, "type": ty.group(1) if ty else None,
                                     "phs": phs, "xml": x, "file": n})
            self.fonts = {}
            for n in names:
                if re.fullmatch(r"ppt/(theme/theme\d+|slideMasters/slideMaster\d+|slideLayouts/slideLayout\d+)\.xml", n):
                    if n.startswith("ppt/theme/") and not self._is_main_theme(z, n, names):
                        continue
                    for f in re.findall(r'<a:latin typeface="([^"]+)"', rd(n)):
                        if not f.startswith("+"):
                            self.fonts.setdefault(f, set()).add(n.rsplit("/", 1)[-1].removesuffix(".xml"))
        self.labels = self._labels()

    @staticmethod
    def _is_main_theme(z, n, names):
        """The theme of the slide master (not of the notes or handout master)."""
        rels = [r for r in names if re.fullmatch(r"ppt/slideMasters/_rels/slideMaster\d+\.xml\.rels", r)]
        return any(n.rsplit("/", 1)[-1] in zread(z, r)[0].decode("utf-8", "replace") for r in rels)

    @staticmethod
    def _ph(sp):
        m = re.search(r"<p:ph\b([^>]*)/?>", sp)
        if not m:
            return None
        attrs = dict(re.findall(r'(\w+)="([^"]*)"', m.group(1)))
        off = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"/>\s*<a:ext cx="(\d+)" cy="(\d+)"', sp)
        box = [int(v) / EMU_PT for v in off.groups()] if off else None
        return {"type": attrs.get("type"), "idx": attrs.get("idx"), "box": box,
                "prompt": "".join(re.findall(r"<a:t>([^<]*)</a:t>", sp)).strip(),
                "custom": attrs.get("hasCustomPrompt") == "1"}

    def area_of(self, box):
        return (box[2] * box[3]) / (self.size[0] * self.size[1]) if box else 0

    def _labels(self):
        """Fixed texts the template puts in a small placeholder of (almost) every layout, such as a
        classification label ("General", "Internal"): a custom prompt that is meant to be shown.
        They are filled on every slide instead of being removed. Footnote prompts that appear on
        only some layouts stay out (they are instructions, not labels)."""
        with_ph = [l for l in self.layouts if l["phs"]]
        count = {}
        for l in with_ph:
            for t in {p["prompt"] for p in l["phs"] if p["custom"] and p["prompt"] and p["type"] in BODYISH
                      and self.area_of(p["box"]) < 0.015 and len(p["prompt"]) <= 30}:
                count[t] = count.get(t, 0) + 1
        return {t for t, c in count.items() if len(with_ph) >= 3 and c >= 0.9 * len(with_ph)}

    def layout(self, name):
        return next((l for l in self.layouts if l["name"] == name), None)

    def match(self, layout_name, box, tol=2.0):
        """The template placeholder at a slide placeholder's box (DeckCraft gives no idx)."""
        l = self.layout(layout_name)
        if not l or not box:
            return None
        for p in l["phs"]:
            if p["box"] and all(abs(a - b) <= tol for a, b in zip(p["box"], box)):
                return p
        return None

    def label_at(self, layout_name, box):
        p = self.match(layout_name, box)
        return p["prompt"] if p and p["prompt"] in self.labels else None

    def _big(self, l):
        return [p for p in l["phs"] if p["type"] in ("body", "obj", None) and self.area_of(p["box"]) >= 0.06]

    def roles(self):
        """Generic role -> layout name. A role whose OOXML type exists keeps DeckCraft's generic name
        (unchanged behaviour); otherwise the layout is chosen by its placeholders and name."""
        out = {}
        for role, ty in ROLE_TYPES.items():
            if any(l["type"] == ty for l in self.layouts):
                out[role] = GENERIC[role]
                continue
            cands = []
            for i, l in enumerate(self.layouts):
                kinds = [p["type"] for p in l["phs"]]
                pics = kinds.count("pic")
                big = self._big(l)
                has_ctr, has_title, has_sub = "ctrTitle" in kinds, "title" in kinds or "ctrTitle" in kinds, "subTitle" in kinds
                if role == "title":
                    ok = has_ctr or (has_title and has_sub and not big and re.search(ROLE_HINT["title"], l["name"], re.I))
                    score = 2 * has_sub - pics
                elif role == "section":
                    # a divider: title and a subtitle, or a section-like name (its text box may be big)
                    ok = has_title and not has_ctr and not pics and len(big) <= 1 and (
                        has_sub or re.search(ROLE_HINT["section"], l["name"], re.I))
                    score = has_sub - len(big)
                elif role == "content":
                    ok = has_title and not has_ctr and len(big) == 1 and not pics
                    score = -3 if re.search(ROLE_HINT["section"], l["name"], re.I) else 0
                elif role == "two":
                    ok = (has_title and not has_ctr and len(big) == 2 and not pics
                          and abs(big[0]["box"][1] - big[1]["box"][1]) < 0.1 * self.size[1])
                    score = 0
                else:   # titleOnly
                    ok = has_title and not has_ctr and not has_sub and not big and not pics
                    score = 0
                if ok:
                    hint = 3 if re.search(ROLE_HINT[role], l["name"], re.I) else 0
                    cands.append((-(score + hint), i, l["name"]))
            out[role] = min(cands)[2] if cands else None
        return out

    def content_box(self, layout_name):
        """The body box of a title-and-content layout, or the area under the title of a title-only
        layout (down to the first small placeholder below, such as a footnote)."""
        l = self.layout(layout_name)
        if not l:
            return None
        big = self._big(l)
        if big:
            return big[0]["box"]
        t = next((p for p in l["phs"] if p["type"] in ("title", "ctrTitle") and p["box"]), None)
        if not t:
            return None
        W, H = self.size
        top = t["box"][1] + t["box"][3] + 0.04 * H
        below = [p["box"][1] for p in l["phs"] if p["box"] and p["box"][1] > top and p is not t]
        bottom = min(below + [0.93 * H]) - 0.03 * H
        return [round(t["box"][0], 2), round(top, 2), round(t["box"][2], 2), round(bottom - top, 2)]

    def title_style(self, layout_name):
        """(size in pt, all caps) of the title placeholder: layout first, then the master."""
        size, caps = None, None
        l = self.layout(layout_name)
        for src in ([re.search(r'<p:ph type="(?:title|ctrTitle)".*?</p:sp>', l["xml"], re.S)] if l else []) + \
                   [re.search(r"<p:titleStyle>.*?</p:titleStyle>", self.master, re.S)]:
            if not src:
                continue
            d = re.search(r"<a:lvl1pPr\b.*?<a:defRPr\b([^>]*)", src.group(0), re.S)
            if d:
                a = dict(re.findall(r'(\w+)="([^"]*)"', d.group(1)))
                size = size or (int(a["sz"]) / 100 if "sz" in a else None)
                caps = caps if caps is not None else (a["cap"] == "all" if "cap" in a else None)
        return size or 32.0, bool(caps)

    def missing_fonts(self):
        """Fonts the theme, master or layouts name that are not installed: {font: [where]}."""
        out = {}
        for f, where in self.fonts.items():
            if font_installed(f) is False:
                out[f] = sorted(where)
        return out


def set_people(pptx: Path, author: str):
    """Author / Last modified by = the author given, or blank: the template's people are not the
    authors of the new deck (DeckCraft keeps the template's Last modified by, revision and dates).
    New dates, revision 1, no last printed. -> True if the template's people were cleared."""
    import datetime as dt
    tmp = pptx.with_name(pptx.name + ".people")
    cleared = False
    now = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    esc = lambda s: s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    with zipfile.ZipFile(pptx) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            data = zi.read(it.filename)
            if it.filename == "docProps/core.xml":
                x = data.decode("utf-8")
                before = re.findall(r"<(?:dc:creator|cp:lastModifiedBy)>([^<]*)<", x)
                cleared = any(b and b != esc(author or "") for b in before)
                for tag, val in (("dc:creator", esc(author or "")), ("cp:lastModifiedBy", esc(author or "")),
                                 ("cp:revision", "1")):
                    if re.search(f"<{tag}>", x) or re.search(f"<{tag}/>", x):
                        x = re.sub(f"<{tag}>[^<]*</{tag}>|<{tag}/>", f"<{tag}>{val}</{tag}>", x)
                    else:
                        x = x.replace("</cp:coreProperties>", f"<{tag}>{val}</{tag}></cp:coreProperties>")
                for tag in ("dcterms:created", "dcterms:modified"):
                    x = re.sub(f"(<{tag}[^>]*>)[^<]*(</{tag}>)", rf"\g<1>{now}\g<2>", x)
                x = re.sub(r"<cp:lastPrinted>[^<]*</cp:lastPrinted>", "", x)
                data = x.encode("utf-8")
            zo.writestr(it, data)
    tmp.replace(pptx)
    return cleared


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("markdown")
    ap.add_argument("-o", "--output", required=True)
    ap.add_argument("--template", default=oc.get("OFFICE_TEMPLATE_PPTX", ""),
                    help="corporate .pptx/.potx (default: OFFICE_TEMPLATE_PPTX; 'none' for a theme)")
    ap.add_argument("--theme", default="Slate", help="DeckCraft theme when there is no template (default Slate)")
    ap.add_argument("--keep-template-slides", action="store_true", help="keep the template's own slides")
    ap.add_argument("--preview", default="", help="PNG contact sheet of the result (rendered with oo_render)")
    ap.add_argument("--no-credits-slide", action="store_true")
    ap.add_argument("--author", default="", help="Author and Last modified by (default: front matter 'author'; else "
                                                 "your identity for the document's organisation, office-config identity; else blank, "
                                                 "never the template's people)")
    a = ap.parse_args()
    warnings = []
    md = Path(a.markdown).resolve()
    out = Path(a.output).resolve()
    if not md.is_file():
        result(False, error=f"no such file: {md}")
    if out.suffix.lower() != ".pptx":
        result(False, error="the output must be a .pptx")
    tpl = Path(a.template).expanduser().resolve() if a.template and a.template.lower() != "none" else None
    if tpl and not tpl.is_file():
        result(False, error=f"template not found: {tpl}")
    if out in (md, tpl):
        result(False, error="OUT must be a new file; never write over the inputs")
    if not shutil.which("pandoc"):
        result(False, error="pandoc is not installed")
    try:
        meta, slides = build_model(md.read_text(encoding="utf-8"), warnings)
    except subprocess.CalledProcessError as e:
        result(False, error=f"pandoc could not read the Markdown: {e.stderr.strip()[:300]}")
    if not slides and not meta.get("title"):
        result(False, error="no slides: use # or ## headings (and a title in the front matter)")
    work = Path(os.path.expanduser(oc.get("OFFICE_WORK_DIR", "~/.local/share/claude-office-skills/work")))
    work.mkdir(parents=True, exist_ok=True)
    stage = Path(tempfile.mkdtemp(prefix="md2deck-", dir=work))
    deck = None
    try:
        deck = Deck(stage)
        tinfo = None
        if tpl:
            t2 = stage / "template.pptx"
            try:
                repaired = norm_template(tpl, t2)
            except zipfile.BadZipFile as e:
                raise RuntimeError(f"the template is not a valid .pptx/.potx: {e}")
            if repaired:
                warn(f"the template has entries with a wrong checksum (CRC), repaired in the copy used: "
                     f"{', '.join(repaired)}", warnings)
            tinfo = TemplateInfo(t2)
            r = deck.tool("open_presentation", path=str(t2))
            # DeckCraft names a theme font by its PostScript name and reports it missing even when its
            # family is installed: ask fontconfig before warning
            missing = {f: ["theme"] for f in (r.get("missingFonts") or []) if font_installed(f) is not True}
            for f, where in tinfo.missing_fonts().items():
                missing.setdefault(f, []).extend(w for w in where if w not in missing.get(f, []))
            if missing:
                warn("fonts the template uses are not installed here: "
                     + "; ".join(f"{f} (in {', '.join(w)})" for f, w in sorted(missing.items()))
                     + " (the deck keeps them; renders here use substitutes; text in a master style that uses "
                       "them, e.g. a deep list level, will look different on machines without them)", warnings)
            if r.get("lostSlides") or r.get("importWarnings"):
                warn(f"DeckCraft import notes: {r.get('lostSlides') or ''} {r.get('importWarnings') or ''}", warnings)
            n0 = len(deck.tool("inspect_document")["slides"])
            if n0 and not a.keep_template_slides:
                for _ in range(n0):
                    deck.cmd("slide.delete", index=0)
        else:
            deck.tool("new_presentation", blank=True, **({"theme": a.theme} if a.theme else {}))
        b = Builder(deck, stage, md.parent, meta, warnings, tinfo)
        if tpl and a.keep_template_slides:
            b.slide = len(deck.tool("inspect_document")["slides"]) - 1
        b.area()   # measured before any slide is added
        b.title_slide()
        with_divider = meta.get("section_slides", True) is not False
        for s in slides:
            if s["kind"] == "section":
                b.section_slide(s, with_divider)
            else:
                b.content_slide(s)
        if not a.no_credits_slide:
            b.credits_slide()
        lang = str(meta.get("lang") or "").strip()
        if lang:
            tag = lang if "-" in lang else LANG_TAGS.get(lang.lower(), lang)
            deck.cmd("format.languageAll", lang=tag)
        if meta.get("slide_numbers") is not None:
            deck.cmd("design.headerFooter", slideNumber=bool(meta["slide_numbers"]), hideOnTitle=True, all=True)
        author = a.author or (", ".join(map(str, meta["author"])) if isinstance(meta.get("author"), list)
                              else str(meta.get("author") or ""))
        if not author:   # the user's identity for the document's organisation (office-config identity)
            import officeidentity as oi
            ident, _src = oi.resolve(for_path=a.markdown, doc=a.template or None)
            author = ident["name"] if ident else ""
        if meta.get("title"):
            deck.cmd("file.properties", title=str(meta["title"]))
        raw = stage / "deck-raw.pptx"
        deck.tool("save_presentation", path=str(raw))
        deck.close()
        deck = None
        fix = subprocess.run(["uv", "run", "-q", "--script", str(HERE / "pptx_fix.py"), str(raw), "-o", str(stage / "deck.pptx")],
                             capture_output=True, text=True)
        last = (fix.stdout.strip().splitlines() or [""])[-1]
        if not last.startswith("RESULT_OK"):
            raise RuntimeError(f"pptx_fix failed: {(last or fix.stderr.strip())[-400:]}")
        fixed = json.loads(last.split(" ", 1)[1])
        cleared = set_people(stage / "deck.pptx", author)
        out.parent.mkdir(parents=True, exist_ok=True)
        tmp_out = out.with_name(out.name + ".part")
        shutil.copyfile(stage / "deck.pptx", tmp_out)
        tmp_out.replace(out)
        report = {"output": str(out), **b.stats, "template": str(tpl) if tpl else None,
                  "credits": len({credit_line(c) for c in b.credits}), "fixed": fixed.get("fixed", {})}
        if tinfo:
            report["layouts"] = b.layouts_report()
            if b.labels_filled:
                report["labels_filled"] = sorted(b.labels_filled)
        if author:
            report["author"] = author
        if cleared:
            report["template_author_cleared"] = True
        if a.preview:
            pv = subprocess.run(["uv", "run", "-q", "--script", str(HERE / "deck_preview.py"), str(out), a.preview],
                                capture_output=True, text=True)
            pl = (pv.stdout.strip().splitlines() or [""])[-1]
            if pl.startswith("RESULT_OK"):
                report["preview"] = json.loads(pl.split(" ", 1)[1]).get("output")
            else:
                warn(f"preview failed: {pl or pv.stderr.strip()[-300:]}", warnings)
        if warnings:
            report["warnings"] = warnings
        result(True, **report)
    except RuntimeError as e:
        result(False, error=str(e), warnings=warnings)
    finally:
        if deck:
            deck.close()
        shutil.rmtree(stage, ignore_errors=True)


if __name__ == "__main__":
    main()
