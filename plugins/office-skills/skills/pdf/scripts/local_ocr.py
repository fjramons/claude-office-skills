"""local_ocr - read page images with a vision model served by llama.cpp on this machine.

Used by `pdf_ops.py extract`. The server is started for one run on a free port of 127.0.0.1 with a
one-time key, in offline mode, and stopped at the end: nothing leaves the computer. The user
brings the model (GGUF + its mmproj) and names it in the configuration:

  PDF_OCR_MODEL, PDF_OCR_MMPROJ                the default model (small and fast, e.g. GLM-OCR)
  PDF_OCR_CAREFUL_MODEL, PDF_OCR_CAREFUL_MMPROJ   optional second model for `--careful` (e.g. Gemma 4)
  PDF_LLAMA_SERVER                             llama-server, when it is not on PATH
"""
import base64
import html
import io
import json
import os
import re
import secrets
import shutil
import socket
import subprocess
import tempfile
import time
import urllib.error
import urllib.request
from collections import Counter
from html.parser import HTMLParser
from pathlib import Path

GENERAL = ("Transcribe this page to Markdown exactly as it appears, in its own language: do not translate, "
           "correct, complete or comment. Write tables as Markdown tables with every row and column, and "
           "formulas in LaTeX. Where something cannot be read write [?]; never guess it.")
GENERAL_TABLES = ("Transcribe only the tables of this page as Markdown tables, with every row and column, "
                  "exactly as they appear. Leave a cell empty when it is empty and write [?] when it cannot "
                  "be read; never guess. If the page has no table, answer NONE.")
MAX_SIDE = 2400      # pixels: more only slows the model down
MAX_TOKENS = 6144
NUMBER = re.compile(r"\d(?:[\d.,/\-]*\d)?")


def config(careful=False):
    """(settings, None) or (None, why it cannot run)."""
    import officeconfig as oc
    pre = "PDF_OCR_CAREFUL_" if careful else "PDF_OCR_"
    path = lambda k: os.path.expanduser(oc.get(k, ""))
    model, mmproj = path(pre + "MODEL"), path(pre + "MMPROJ")
    server = path("PDF_LLAMA_SERVER") or shutil.which("llama-server") or ""
    if not model or not mmproj:
        return None, f"no local model configured ({pre}MODEL and {pre}MMPROJ)"
    for k, f in ((pre + "MODEL", model), (pre + "MMPROJ", mmproj)):
        if not Path(f).is_file():
            return None, f"{k} points to a file that does not exist: {f}"
    if not server or not shutil.which(server):
        return None, "llama-server not found (install llama.cpp or set PDF_LLAMA_SERVER)"
    return {"model": model, "mmproj": mmproj, "server": server, "name": Path(model).stem,
            "glm": "glm-ocr" in Path(model).name.lower()}, None


def prepare(image):
    """An image file as an upright PNG (phone photos carry their rotation in EXIF), base64."""
    from PIL import Image, ImageOps
    with Image.open(image) as im:
        im = ImageOps.exif_transpose(im).convert("RGB")
        im.thumbnail((MAX_SIDE, MAX_SIDE))
        buf = io.BytesIO()
        im.save(buf, "PNG")
    return base64.b64encode(buf.getvalue()).decode()


class Server:
    def __init__(self, cfg, start_timeout=180):
        self.cfg, self.start_timeout, self.proc = cfg, start_timeout, None

    def __enter__(self):
        with socket.socket() as s:
            s.bind(("127.0.0.1", 0))
            port = s.getsockname()[1]
        self.url, self.key = f"http://127.0.0.1:{port}", secrets.token_hex(16)
        # the user's LLAMA_* variables could change the address, the model or allow downloads
        env = {k: v for k, v in os.environ.items() if not k.startswith("LLAMA_")}
        env["LLAMA_API_KEY"] = self.key
        argv = [self.cfg["server"], "-m", self.cfg["model"], "--mmproj", self.cfg["mmproj"], "--host", "127.0.0.1",
                "--port", str(port), "-c", "16384", "-np", "1", "--jinja", "--offline"]
        if "gemma-4" in self.cfg["name"].lower():   # its default image detail is too low for small print
            argv += ["--image-min-tokens", "1120", "--image-max-tokens", "1120", "-b", "2048", "-ub", "2048"]
        # never a proxy: these are the user's documents
        self.http = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        self.log = tempfile.TemporaryFile()
        self.proc = subprocess.Popen(argv, stdin=subprocess.DEVNULL, stdout=self.log, stderr=subprocess.STDOUT, env=env)
        try:
            end = time.time() + self.start_timeout
            while time.time() < end:
                if self.proc.poll() is not None:
                    raise RuntimeError("llama-server stopped while loading the model: " + self.tail())
                try:
                    if self.http.open(self.url + "/health", timeout=5).status == 200:
                        return self
                except OSError:
                    pass
                time.sleep(0.3)
            raise RuntimeError("llama-server did not get ready in time: " + self.tail())
        except BaseException:
            self.__exit__()
            raise

    def tail(self):
        self.log.seek(0)
        return self.log.read().decode("utf-8", "replace").strip()[-400:]

    def __exit__(self, *exc):
        if self.proc and self.proc.poll() is None:
            self.proc.terminate()
            try:
                self.proc.wait(10)
            except subprocess.TimeoutExpired:
                self.proc.kill()
                self.proc.wait()
        self.log.close()

    def ask(self, png, tables=False, timeout=900):
        """(text, complete?)"""
        if self.cfg["glm"]:
            prompt = "Table Recognition:" if tables else "Text Recognition:"
        else:
            prompt = GENERAL_TABLES if tables else GENERAL
        body = {"messages": [{"role": "user", "content": [
                    {"type": "image_url", "image_url": {"url": "data:image/png;base64," + png}},
                    {"type": "text", "text": prompt}]}],
                "temperature": 0, "max_tokens": MAX_TOKENS, "chat_template_kwargs": {"enable_thinking": False}}
        req = urllib.request.Request(self.url + "/v1/chat/completions", json.dumps(body).encode(),
                                     {"Content-Type": "application/json", "Authorization": "Bearer " + self.key})
        try:
            choice = json.load(self.http.open(req, timeout=timeout))["choices"][0]
        except urllib.error.HTTPError as e:
            raise RuntimeError("the local model failed: " + e.read().decode("utf-8", "replace")[:300])
        return (choice["message"].get("content") or "").strip(), choice.get("finish_reason") == "stop"


# ---------------------------------------------------------------- tables

class _Tables(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tables, self.cell, self.span = [], None, 1

    def handle_starttag(self, tag, attrs):
        if tag == "table":
            self.tables.append([])
        elif tag == "tr" and self.tables:
            self.tables[-1].append([])
        elif tag in ("td", "th") and self.tables:
            if not self.tables[-1]:
                self.tables[-1].append([])
            span = dict(attrs).get("colspan") or "1"
            self.cell, self.span = [], min(int(span), 50) if span.isdigit() else 1
        elif tag == "br" and self.cell is not None:
            self.cell.append(" ")

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self.cell is not None:
            self.tables[-1][-1] += [" ".join("".join(self.cell).split())] + [""] * (self.span - 1)
            self.cell = None

    def handle_data(self, data):
        if self.cell is not None:
            self.cell.append(data)


def html_tables(text):
    """The HTML tables of a model's answer as Markdown tables ([] when there are none)."""
    p = _Tables()
    p.feed(text)
    out = []
    for t in p.tables:
        rows = [r for r in t if any(r)]
        if not rows:
            continue
        w = max(map(len, rows))
        line = lambda r: "| " + " | ".join(c.replace("|", "\\|") for c in r + [""] * (w - len(r))) + " |"
        out.append("\n".join([line(rows[0]), "|" + "---|" * w] + [line(r) for r in rows[1:]]))
    return out


def inline_tables(text):
    """Text with any HTML table turned into Markdown and entities resolved."""
    text = re.sub(r"(?is)<table.*?</table>", lambda m: "\n" + "\n\n".join(html_tables(m.group(0))) + "\n", text)
    return html.unescape(text)


def numbers(text):
    return Counter(NUMBER.findall(text))


def looping(text):
    """Did the model get stuck repeating itself? (the usual way these models go wrong)"""
    lines = [l.strip() for l in text.splitlines() if len(l.strip()) > 3]
    return any(len(set(lines[i:i + 8])) == 1 for i in range(len(lines) - 7)) or bool(re.search(r"(.{4,60}?)\1{11,}", text))
