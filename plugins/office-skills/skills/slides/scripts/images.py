# /// script
# requires-python = ">=3.10"
# dependencies = ["pillow>=10,<13"]
# ///
"""images - find openly licensed pictures for a deck and fetch them with their credits.

  search QUERY [--source openverse|commons|both] [-n 8] [--allow-nc] [--save RESULTS.json]
        Searches Openverse and Wikimedia Commons (no account needed). By default only licences
        that allow commercial use and changes (CC0, public domain, CC BY, CC BY-SA). Prints one
        line per result and saves them (with licence data) to RESULTS.json. Search only: nothing
        is downloaded.
  fetch RESULTS.json --pick 1,3 --to DIR
        Downloads the picked results into DIR (raster images only: PNG/JPEG/GIF/WebP, at most
        25 MB, checked to be a real image) and records title, author, licence and source page in
        DIR/credits.json, which md2deck reads to credit each picture.
  credits DIR
        Lists the credits recorded in DIR.

Downloads only URLs that came from a search result. Last line: RESULT_OK {json} or RESULT_ERROR {json}.
"""
import argparse
import datetime as dt
import html
import io
import json
import re
import sys
import urllib.parse
import urllib.request
from pathlib import Path

from PIL import Image

UA = "claude-office-skills/0.1 (office presentation helper; contact via the project repository)"
MAX_BYTES = 25 * 1024 * 1024
OK_LIC = re.compile(r"^(cc0|pdm|public domain|pd|cc[ -]?by(-sa)?( \d(\.\d)?)?|by(-sa)?)$", re.I)


def result(ok, **kw):
    print(("RESULT_OK " if ok else "RESULT_ERROR ") + json.dumps(kw, ensure_ascii=False))
    sys.exit(0 if ok else 1)


def get_json(url):
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept": "application/json"})
    with urllib.request.urlopen(req, timeout=30) as r:
        return json.loads(r.read().decode("utf-8"))


def strip_html(s):
    return html.unescape(re.sub(r"<[^>]+>", "", s or "")).strip()


def search_openverse(q, n, allow_nc):
    params = {"q": q, "page_size": str(min(n * 2, 40)), "mature": "false"}
    if not allow_nc:
        params["license_type"] = "commercial,modification"
    d = get_json("https://api.openverse.org/v1/images/?" + urllib.parse.urlencode(params))
    out = []
    for r in d.get("results", []):
        if (r.get("filetype") or "").lower() == "svg" or (r.get("url") or "").lower().endswith(".svg"):
            continue
        lic = (r.get("license") or "").lower()
        name = {"cc0": "CC0", "pdm": "Public domain"}.get(lic, f"CC {lic.upper()} {r.get('license_version') or ''}".strip())
        out.append({"source": "openverse/" + (r.get("source") or "?"), "title": r.get("title") or "", "creator": r.get("creator") or "",
                    "license": name, "license_url": r.get("license_url") or "", "source_page": r.get("foreign_landing_url") or "",
                    "url": r.get("url") or "", "width": r.get("width"), "height": r.get("height")})
    return out[:n]


def search_commons(q, n, allow_nc):
    params = {"action": "query", "format": "json", "generator": "search", "gsrnamespace": "6",
              "gsrsearch": f"{q} filetype:bitmap", "gsrlimit": str(min(n * 2, 40)), "prop": "imageinfo",
              "iiprop": "url|size|mime|extmetadata", "iiurlwidth": "1920"}
    d = get_json("https://commons.wikimedia.org/w/api.php?" + urllib.parse.urlencode(params))
    out = []
    pages = sorted((d.get("query") or {}).get("pages", {}).values(), key=lambda p: p.get("index", 0))
    for p in pages:
        ii = (p.get("imageinfo") or [{}])[0]
        m = ii.get("extmetadata") or {}
        lic = strip_html((m.get("LicenseShortName") or {}).get("value"))
        if not allow_nc and not OK_LIC.match(lic.replace("Public Domain", "public domain")):
            continue
        out.append({"source": "wikimedia-commons", "title": strip_html((m.get("ObjectName") or {}).get("value")) or p["title"][5:],
                    "creator": strip_html((m.get("Artist") or {}).get("value"))[:120], "license": lic,
                    "license_url": strip_html((m.get("LicenseUrl") or {}).get("value")),
                    "source_page": ii.get("descriptionurl") or "", "url": ii.get("thumburl") or ii.get("url") or "",
                    "width": ii.get("thumbwidth") or ii.get("width"), "height": ii.get("thumbheight") or ii.get("height")})
    return out[:n]


def cmd_search(a):
    res, errors = [], []
    for src, fn in (("openverse", search_openverse), ("commons", search_commons)):
        if a.source in (src, "both"):
            try:
                res += fn(a.query, a.n, a.allow_nc)
            except Exception as e:   # one source down is not fatal
                errors.append(f"{src}: {e}")
    if not res:
        result(False, error="no results" + (f" ({'; '.join(errors)})" if errors else ""), query=a.query)
    for i, r in enumerate(res, 1):
        r["n"] = i
        print(f"{i:>2}. {r['title'][:60]!r} — {r['creator'][:40] or '?'} — {r['license']} — {r['width']}×{r['height']} — {r['source_page']}")
    save = Path(a.save or "image-search.json")
    save.write_text(json.dumps({"query": a.query, "results": res}, ensure_ascii=False, indent=1), encoding="utf-8")
    result(True, results=len(res), saved=str(save), **({"source_errors": errors} if errors else {}))


def safe_name(title, n, ext):
    base = re.sub(r"[^\w\-]+", "-", title.lower(), flags=re.U).strip("-")[:40] or f"image-{n}"
    return f"{base}{ext}"


def cmd_fetch(a):
    data = json.loads(Path(a.results).read_text(encoding="utf-8"))
    by_n = {r["n"]: r for r in data.get("results", [])}
    picks = [int(x) for x in re.split(r"[,\s]+", a.pick.strip()) if x]
    dest = Path(a.to)
    dest.mkdir(parents=True, exist_ok=True)
    cred_file = dest / "credits.json"
    credits = json.loads(cred_file.read_text(encoding="utf-8")) if cred_file.is_file() else {}
    got, errors = [], []
    for n in picks:
        r = by_n.get(n)
        if not r:
            errors.append({"pick": n, "error": "not in the results"}); continue
        url = r["url"]
        if not url.startswith("https://"):
            errors.append({"pick": n, "error": "not an https URL"}); continue
        try:
            req = urllib.request.Request(url, headers={"User-Agent": UA})
            with urllib.request.urlopen(req, timeout=60) as resp:
                blob = resp.read(MAX_BYTES + 1)
            if len(blob) > MAX_BYTES:
                raise ValueError("larger than 25 MB")
            with Image.open(io.BytesIO(blob)) as im:
                im.verify()
            with Image.open(io.BytesIO(blob)) as im:
                fmt = (im.format or "").upper()
                size = im.size
            ext = {"JPEG": ".jpg", "PNG": ".png", "GIF": ".gif", "WEBP": ".webp"}.get(fmt)
            if not ext:
                raise ValueError(f"unsupported image format {fmt or '?'}")
            if ext == ".webp":   # PowerPoint does not take WebP: store a PNG
                with Image.open(io.BytesIO(blob)) as im:
                    bio = io.BytesIO(); im.save(bio, "PNG"); blob = bio.getvalue(); ext = ".png"
            name = safe_name(r["title"], n, ext)
            k = 2
            while (dest / name).exists() and credits.get(name, {}).get("url") != url:
                name = safe_name(r["title"], n, f"-{k}{ext}"); k += 1
            (dest / name).write_bytes(blob)
            credits[name] = {k2: r.get(k2) for k2 in ("title", "creator", "license", "license_url", "source_page", "source", "url")}
            credits[name]["fetched"] = dt.date.today().isoformat()
            got.append({"pick": n, "file": str(dest / name), "size": list(size), "license": r["license"]})
        except Exception as e:
            errors.append({"pick": n, "error": str(e)[:200]})
    cred_file.write_text(json.dumps(credits, ensure_ascii=False, indent=1), encoding="utf-8")
    result(not errors, fetched=got, errors=errors, credits=str(cred_file))


def cmd_credits(a):
    f = Path(a.dir) / "credits.json"
    c = json.loads(f.read_text(encoding="utf-8")) if f.is_file() else {}
    for name, r in c.items():
        print(f"{name}: «{r.get('title')}» — {r.get('creator') or '?'} — {r.get('license')} — {r.get('source_page')}")
    result(True, images=len(c))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("search"); s.add_argument("query"); s.add_argument("--source", default="both", choices=["openverse", "commons", "both"])
    s.add_argument("-n", type=int, default=8); s.add_argument("--allow-nc", action="store_true"); s.add_argument("--save")
    f = sub.add_parser("fetch"); f.add_argument("results"); f.add_argument("--pick", required=True); f.add_argument("--to", required=True)
    c = sub.add_parser("credits"); c.add_argument("dir")
    a = ap.parse_args()
    {"search": cmd_search, "fetch": cmd_fetch, "credits": cmd_credits}[a.cmd](a)


if __name__ == "__main__":
    main()
