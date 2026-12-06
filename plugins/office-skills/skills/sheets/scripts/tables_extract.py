# /// script
# requires-python = ">=3.10"
# dependencies = ["lxml>=5,<7", "pdfplumber>=0.11"]
# ///
"""tables_extract - find the tables in a PDF, Word document, web page or CSV and turn them into a
spec for xlsx_build.py: one sheet per table, numbers as real numbers (not text), with a number format
per column.

  tables_extract.py IN [--pages 2-4] [--decimal comma|dot] [--min-rows 2] -o SPEC.json
  tables_extract.py IN --list                    the tables found, with their size and first row

Numbers are read the way the document writes them: "1.234,56" or "1,234.56", "12,5 %", "-3,2",
"(1.234)" (negative), "1.234,56 \\u20ac", "$1,234.56". The decimal separator is decided per table from
the cells themselves; when they do not tell (only "1.234"), --decimal decides, or else the
document language, or else the user's locale. Dates such as 31/01/2026 become real dates (day first
when the decimal separator is a comma, month first otherwise). Cells that are not clearly numbers
stay text, so codes such as "00123" or "ES-2026" keep their leading zeros and letters.

Then: review the spec (sheet names, headers) and build it with xlsx_build.py SPEC.json -o OUT.xlsx.
Last line: RESULT_OK {json} or RESULT_ERROR {json}.
"""
import argparse
import csv
import io
import json
import locale
import os
import re
import sys
import zipfile
from pathlib import Path

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
CURRENCY = "\u20ac$\u00a3\u00a5"
NUM_RX = re.compile(r"^\(?[-+\u2212]?\s*[" + CURRENCY + r"]?\s*[-+\u2212]?\d[\d.,'\u00a0\u202f ]*\s*[" + CURRENCY
                    + r"%]?\)?\s*[" + CURRENCY + r"%]?$")
COMMA_DEC = re.compile(r"^\d{1,3}(?:[.\u00a0\u202f ]\d{3})+,\d+$|^\d+,\d{1,2}$|^\d+,\d{4,}$")
DOT_DEC = re.compile(r"^\d{1,3}(?:[,\u00a0\u202f ]\d{3})+\.\d+$|^\d+\.\d{1,2}$|^\d+\.\d{4,}$")
DATE_RX = re.compile(r"^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})$")
ISO_RX = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def done(ok, **kw):
    print(("RESULT_OK " if ok else "RESULT_ERROR ") + json.dumps(kw, ensure_ascii=False, default=str))
    sys.exit(0 if ok else 1)


def clean(t):
    return re.sub(r"\s+", " ", (t or "").replace("\u00ad", "")).strip()


# ---------------------------------------------------------------- readers -> [(where, rows)]

def read_csv(path):
    raw = Path(path).read_bytes()
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    try:
        dialect = csv.Sniffer().sniff(text[:20000], delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel_tab if path.lower().endswith(".tsv") else csv.excel
    rows = [[clean(c) for c in r] for r in csv.reader(io.StringIO(text), dialect)]
    return [(Path(path).stem, rows)], None


def read_docx(path):
    from lxml import etree
    with zipfile.ZipFile(path) as z:
        root = etree.fromstring(z.read("word/document.xml"))
        lang = None
        if "word/styles.xml" in z.namelist():
            st = etree.fromstring(z.read("word/styles.xml"))
            el = st.find(f".//{{{W}}}rPrDefault//{{{W}}}lang")
            lang = el.get(f"{{{W}}}val") if el is not None else None
    out = []
    for k, tbl in enumerate(root.iter(f"{{{W}}}tbl"), start=1):
        if tbl.getparent().tag == f"{{{W}}}tc":
            continue   # nested tables: their text is already in the outer cell
        rows = []
        for tr in tbl.findall(f"{{{W}}}tr"):
            row = []
            for tc in tr.findall(f"{{{W}}}tc"):
                text = clean(" ".join("".join(t.text or "" for t in p.iter(f"{{{W}}}t")) for p in tc.iter(f"{{{W}}}p")))
                span = tc.find(f"{{{W}}}tcPr/{{{W}}}gridSpan")
                row.append(text)
                row.extend([""] * (int(span.get(f"{{{W}}}val")) - 1 if span is not None else 0))
            rows.append(row)
        out.append((f"Table {k}", rows))
    return out, lang


def read_html(path):
    from lxml import html
    doc = html.fromstring(Path(path).read_bytes())
    lang = doc.get("lang")
    out = []
    for k, t in enumerate(doc.iter("table"), start=1):
        rows = []
        for tr in t.iter("tr"):
            row = []
            for td in tr:
                if td.tag not in ("td", "th"):
                    continue
                row.append(clean(td.text_content()))
                row.extend([""] * (int(td.get("colspan", "1") or 1) - 1))
            if row:
                rows.append(row)
        cap = t.find("caption")
        out.append((clean(cap.text_content()) if cap is not None else f"Table {k}", rows))
    return out, lang


def read_pdf(path, pages):
    import pdfplumber
    out = []
    with pdfplumber.open(path) as pdf:
        n = len(pdf.pages)
        sel = range(1, n + 1) if not pages else pages
        for p in sel:
            if not 1 <= p <= n:
                continue
            page = pdf.pages[p - 1]
            found = page.extract_tables()
            if not found:   # tables drawn without lines: try text alignment
                found = page.extract_tables({"vertical_strategy": "text", "horizontal_strategy": "text"})
                found = [t for t in found if len(t) >= 2 and max(len(r) for r in t) >= 2]
            for k, t in enumerate(found, start=1):
                out.append((f"Page {p}" + (f" table {k}" if len(found) > 1 else ""),
                            [[clean(c) for c in r] for r in t]))
    return out, None


# ---------------------------------------------------------------- numbers

def decide_decimal(cells, fallback):
    comma = sum(1 for c in cells if COMMA_DEC.match(strip_num(c)))
    dot = sum(1 for c in cells if DOT_DEC.match(strip_num(c)))
    if comma > dot:
        return ","
    if dot > comma:
        return "."
    return fallback


def strip_num(c):
    return re.sub(r"[" + CURRENCY + r"%()\s+\-\u2212]", "", c)


def parse_number(c, dec):
    """(value, kind) with kind number|percent|currency:<symbol>, or None if c is not clearly a number."""
    t = c.strip()
    if not t or not NUM_RX.match(t) or not re.search(r"\d", t):
        return None
    body = strip_num(t)
    if re.match(r"^0\d", body) and dec not in body:
        return None   # leading zero: a code, not a number
    thousands = "." if dec == "," else ","
    groups = body.split(dec)
    if len(groups) > 2:
        return None
    ip = groups[0]
    if thousands in ip or "'" in ip or "\u00a0" in ip or "\u202f" in ip or " " in ip:
        parts = re.split(r"[" + re.escape(thousands) + r"'\u00a0\u202f ]", ip)
        if not all(len(x) == 3 for x in parts[1:]) or not parts[0]:
            return None
        ip = "".join(parts)
    if not ip.isdigit() or (len(groups) == 2 and not groups[1].isdigit()):
        return None
    v = float(ip + ("." + groups[1] if len(groups) == 2 else ""))
    if t.startswith("(") and ")" in t or re.match(r"^\(?\s*[" + CURRENCY + r"]?\s*[-\u2212]", t):
        v = -v
    if v.is_integer() and len(groups) == 1:
        v = int(v)
    if "%" in t:
        return round(v / 100, 12), "percent", len(groups[1]) if len(groups) == 2 else 0
    sym = next((ch for ch in t if ch in CURRENCY), None)
    return v, ("currency:" + sym if sym else "number"), len(groups[1]) if len(groups) == 2 else 0


def parse_date(c, dec):
    m = DATE_RX.match(c.strip())
    if not m:
        return c.strip() if ISO_RX.match(c.strip()) else None
    a, b, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    d, mth = (a, b) if dec == "," else (b, a)
    if a > 12 >= b:
        d, mth = a, b
    elif b > 12 >= a:
        d, mth = b, a
    if not (1 <= mth <= 12 and 1 <= d <= 31):
        return None
    return f"{y:04d}-{mth:02d}-{d:02d}"


def column_format(kinds, decimals):
    places = max(decimals) if decimals else 0
    frac = ("." + "0" * min(places, 4)) if places else ""
    if kinds and all(k == "percent" for k in kinds):
        return "0" + frac + "%"
    cur = {k.split(":", 1)[1] for k in kinds if k.startswith("currency:")}
    if len(cur) == 1:
        sym = cur.pop()
        return f"#,##0{frac} {sym}" if sym == "\u20ac" else f"{sym}#,##0{frac}"
    return "#,##0" + frac


def to_sheet(title, rows, dec_fallback, used):
    rows = [r for r in rows if any(c for c in r)]
    width = max((len(r) for r in rows), default=0)
    rows = [r + [""] * (width - len(r)) for r in rows]
    caption = []
    while width >= 3 and len(rows) > 2 and sum(1 for c in rows[0] if c) <= 1 < sum(1 for c in rows[1] if c):
        caption.append(next(c for c in rows.pop(0) if c))   # a title line above the table, not its header
    # drop empty columns
    keep = [j for j in range(width) if any(r[j] for r in rows)]
    rows = [[r[j] for j in keep] for r in rows]
    cells = [c for r in rows[1:] for c in r if c]
    dec = decide_decimal(cells, dec_fallback)
    out_rows = [rows[0]] if rows else []
    columns = {}
    kinds = {j: [] for j in range(len(keep))}
    decs = {j: [] for j in range(len(keep))}
    text_cells = {j: 0 for j in range(len(keep))}
    for r in rows[1:]:
        new = []
        for j, c in enumerate(r):
            if not c:
                new.append(None)
                continue
            n = parse_number(c, dec)
            d = None if n else parse_date(c, dec)
            if n:
                new.append(n[0]); kinds[j].append(n[1]); decs[j].append(n[2])
            elif d:
                new.append(d); kinds[j].append("date")
            else:
                new.append(c); text_cells[j] += 1
        out_rows.append(new)
    from_col = lambda j: "".join(chr(65 + x) for x in _letters(j))  # noqa: E731
    for j in range(len(keep)):
        k = [x for x in kinds[j] if x != "date"]
        if k and not any(x == "date" for x in kinds[j]):
            columns[from_col(j)] = {"format": column_format(k, decs[j])}
        elif kinds[j] and all(x == "date" for x in kinds[j]):
            columns[from_col(j)] = {"format": "dd/mm/yyyy" if dec == "," else "yyyy-mm-dd"}
    name = re.sub(r"[\[\]:*?/\\]", " ", title).strip()[:31] or "Table"
    base, i = name, 2
    while name.lower() in used:
        name = f"{base[:28]} {i}"; i += 1
    used.add(name.lower())
    sheet = {"name": name, "rows": out_rows, "table": True, "freeze": True}
    if caption:
        sheet["caption"] = " / ".join(caption)
    if columns:
        sheet["columns"] = columns
    return sheet, dec


def _letters(j):
    out = []
    j += 1
    while j:
        j, r = divmod(j - 1, 26)
        out.insert(0, r)
    return out


def parse_pages(spec):
    pages = []
    for part in (spec or "").split(","):
        if "-" in part:
            a, b = part.split("-", 1)
            pages.extend(range(int(a), int(b) + 1))
        elif part.strip():
            pages.append(int(part))
    return pages


def default_decimal(lang):
    lang = (lang or "").replace("_", "-").lower()
    if not lang:
        loc = os.environ.get("LC_ALL") or os.environ.get("LC_NUMERIC") or os.environ.get("LANG") or ""
        if not loc:
            try:
                loc = locale.getlocale()[0] or ""
            except ValueError:
                loc = ""
        lang = loc.replace("_", "-").lower()
    dot_langs = ("en", "ja", "zh", "ko", "he", "th", "hi", "ga", "mt")
    return "." if not lang or lang.split("-")[0] in dot_langs or lang in ("de-ch", "fr-ch", "it-ch", "es-mx", "es-us") else ","


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input")
    ap.add_argument("-o", "--output")
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--pages")
    ap.add_argument("--decimal", choices=["comma", "dot"])
    ap.add_argument("--min-rows", type=int, default=2)
    a = ap.parse_args()
    ext = Path(a.input).suffix.lower()
    try:
        if ext in (".csv", ".tsv", ".txt"):
            tables, lang = read_csv(a.input)
        elif ext in (".docx", ".docm", ".dotx"):
            tables, lang = read_docx(a.input)
        elif ext in (".html", ".htm", ".xhtml"):
            tables, lang = read_html(a.input)
        elif ext == ".pdf":
            tables, lang = read_pdf(a.input, parse_pages(a.pages))
        else:
            done(False, error=f"{ext or 'this file'} is not supported: csv, tsv, docx, html or pdf "
                              "(convert .doc/.odt/.rtf to .docx first with office-convert)")
    except (OSError, zipfile.BadZipFile, KeyError, ValueError) as e:
        done(False, error=f"cannot read {a.input}: {e}")
    tables = [(w, r) for w, r in tables if len([x for x in r if any(x)]) >= a.min_rows]
    if not tables:
        done(False, error="no tables found", hint="a scanned PDF has no text: it needs OCR first (pdf skill)"
             if ext == ".pdf" else None)
    if a.list:
        for w, r in tables:
            first = next((x for x in r if any(x)), [])
            print(f"{w}: {len(r)} rows x {max(len(x) for x in r)} columns | " + " | ".join(first)[:200])
        done(True, tables=len(tables))
    if not a.output:
        done(False, error="-o SPEC.json is needed (or --list)")
    fallback = {"comma": ",", "dot": "."}.get(a.decimal) or default_decimal(lang)
    used, sheets, report = set(), [], []
    for w, r in tables:
        sheet, dec = to_sheet(w, r, fallback, used)
        sheets.append(sheet)
        report.append({"sheet": sheet["name"], "from": w, "rows": len(sheet["rows"]),
                       "columns": len(sheet["rows"][0]) if sheet["rows"] else 0, "decimal": dec,
                       "number_columns": sorted(sheet.get("columns", {})),
                       **({"title_above": sheet["caption"]} if sheet.get("caption") else {})})
    Path(a.output).write_text(json.dumps({"sheets": sheets}, ensure_ascii=False, indent=1), encoding="utf-8")
    done(True, output=a.output, tables=report)


if __name__ == "__main__":
    main()
