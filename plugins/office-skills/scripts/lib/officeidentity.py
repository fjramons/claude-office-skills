"""The user's identities for document authorship (Python side). Standard library only.

Office keeps who wrote a document in two places:
  docProps/core.xml        dc:creator / cp:lastModifiedBy: a display NAME only (no e-mail field);
                           Word looks that exact name up in the organisation's directory to show
                           the person's card and e-mail, so it must be the directory name
                           ("Jane Doe (ABC1 R)"), not a git or personal spelling.
  word/people.xml,         the authors of comments and tracked changes: name + providerId "AD" +
  ppt/authors.xml          userId "S::<e-mail>::<directory object id>" (Microsoft Entra ID).

One identity per organisation, keyed by e-mail domain, in <config dir>/identities.json (local to
the machine, never in the repository):
  [{"domain": "example.com", "name": "Jane Doe (ABC1 R)", "email": "jane.doe@example.com",
    "provider": "AD", "object_id": "<uuid or empty>", "tenant": "<Entra tenant id or empty>",
    "default": false}]

Which identity a document gets (resolve): an explicit domain; else the domain of the local git
user.email of the repository that holds the file; else the document's own organisation (its
sensitivity label's tenant, or the e-mail domain of the people already in it); else the entry
marked default; else the plain name in OFFICE_AUTHOR. Never a folder name.
"""
import json
import os
import re
import subprocess
import tempfile
import zipfile
from pathlib import Path

import officeconfig as mc

USERID_RX = re.compile(r"^S::([^:]+@[^:]+)::([0-9a-fA-F-]{36})$")
CORE = "docProps/core.xml"


def identities_file() -> Path:
    env = os.environ.get("OFFICE_SKILLS_IDENTITIES")
    return Path(env) if env else mc.config_dir() / "identities.json"


def load() -> list:
    p = identities_file()
    if not p.is_file():
        return []
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
    except ValueError:
        return []
    return [d for d in data if isinstance(d, dict) and d.get("domain") and d.get("name")] if isinstance(data, list) else []


def save_all(items: list) -> None:
    p = identities_file()
    p.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=p.parent, prefix=".identities.")
    with os.fdopen(fd, "w", encoding="utf-8") as fh:
        json.dump(items, fh, ensure_ascii=False, indent=1)
        fh.write("\n")
    os.chmod(tmp, 0o600)
    os.replace(tmp, p)


def domain_of(email: str) -> str:
    return email.rsplit("@", 1)[-1].lower() if email and "@" in email else ""


def git_local_email(path) -> str:
    """user.email set in the repository that holds `path` (its own config, not the global one)."""
    d = Path(path).expanduser()
    d = d if d.is_dir() else d.parent
    if not d.is_dir():
        return ""
    try:
        r = subprocess.run(["git", "-C", str(d), "config", "--local", "user.email"],
                           capture_output=True, text=True, timeout=10)
    except (OSError, subprocess.SubprocessError):
        return ""
    return r.stdout.strip() if r.returncode == 0 else ""


def git_global_name() -> str:
    try:
        r = subprocess.run(["git", "config", "user.name"], capture_output=True, text=True, timeout=10)
    except (OSError, subprocess.SubprocessError):
        return ""
    return r.stdout.strip()


def _read(z: zipfile.ZipFile, name: str) -> str:
    return z.read(name).decode("utf-8", "ignore") if name in z.namelist() else ""


def doc_facts(path) -> dict:
    """What a .docx/.pptx/.xlsx says about its people and organisation."""
    facts = {"last_modified_by": "", "creator": "", "people": [], "tenant": ""}
    try:
        z = zipfile.ZipFile(path)
    except (OSError, zipfile.BadZipFile):
        return facts
    with z:
        core = _read(z, CORE)
        for key, tag in (("creator", "dc:creator"), ("last_modified_by", "cp:lastModifiedBy")):
            m = re.search(rf"<{tag}>([^<]*)</{tag}>", core)
            facts[key] = unescape(m.group(1)).strip() if m else ""
        people = _read(z, "word/people.xml")
        for m in re.finditer(r'<w15:person\b[^>]*w15:author="([^"]*)"[^>]*>(.*?)</w15:person>', people, re.S):
            pi = re.search(r'w15:providerId="([^"]*)"[^>]*w15:userId="([^"]*)"', m.group(2))
            facts["people"].append({"name": unescape(m.group(1)), "provider": pi.group(1) if pi else "",
                                    "user_id": unescape(pi.group(2)) if pi else ""})
        authors = _read(z, "ppt/authors.xml")
        for m in re.finditer(r"<p188:author\b([^>]*)/?>", authors):
            at = dict(re.findall(r'(\w+)="([^"]*)"', m.group(1)))
            facts["people"].append({"name": unescape(at.get("name", "")), "provider": at.get("providerId", ""),
                                    "user_id": unescape(at.get("userId", ""))})
        custom = _read(z, "docProps/custom.xml")
        m = re.search(r'name="MSIP_Label_[^"]*_SiteId"><vt:lpwstr>\{?([0-9a-fA-F-]{36})\}?<', custom) or \
            re.search(r'siteId="\{?([0-9a-fA-F-]{36})\}?"', _read(z, "docMetadata/LabelInfo.xml"))
        facts["tenant"] = m.group(1).lower() if m else ""
    return facts


def unescape(s: str) -> str:
    return s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"').replace("&apos;", "'").replace("&amp;", "&")


def escape(s: str) -> str:
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def learn(path, name=None, email=None, git_dir=None, default=False) -> dict:
    """Add or update the identity of the person who last saved `path` with their organisation
    account (or `name`). The e-mail and directory object id come from the document's people
    when that person commented or tracked changes in it; else from `email` or the local git
    user.email of `git_dir`. Raises ValueError when no e-mail can be found."""
    f = doc_facts(path)
    name = (name or f["last_modified_by"]).strip()
    if not name:
        raise ValueError("the document has no Last modified by: pass --name")
    oid = ""
    for p in f["people"]:
        m = USERID_RX.match(p["user_id"] or "")
        if p["name"] == name and p["provider"] == "AD" and m:
            email = email or m.group(1); oid = m.group(2).lower()
            break
    if not email and git_dir:
        email = git_local_email(git_dir)
    if not email:
        raise ValueError("no e-mail for this identity: pass --email, or --email-from-git <a repository of "
                         "that organisation>, or learn from a document where you commented")
    ident = {"domain": domain_of(email), "name": name, "email": email, "provider": "AD",
             "object_id": oid, "tenant": f["tenant"], "default": bool(default)}
    items = load()
    old = next((d for d in items if d.get("domain") == ident["domain"]), None)
    if old:
        ident["object_id"] = ident["object_id"] or old.get("object_id", "")
        ident["tenant"] = ident["tenant"] or old.get("tenant", "")
        ident["default"] = ident["default"] or bool(old.get("default"))
        items = [d for d in items if d is not old]
    if ident["default"]:
        for d in items:
            d["default"] = False
    items.append(ident)
    save_all(items)
    return ident


def resolve(domain=None, for_path=None, doc=None):
    """(identity, source) or (None, None). See the module docstring for the order."""
    items = load()
    by_domain = {d["domain"].lower(): d for d in items}
    if domain:
        d = by_domain.get(domain.lower())
        return (d, f"domain {domain}") if d else (None, None)
    for p in (for_path, doc):
        if p:
            e = git_local_email(p)
            if domain_of(e) in by_domain:
                return by_domain[domain_of(e)], "git user.email of the repository"
    if doc and Path(doc).is_file():
        f = doc_facts(doc)
        if f["tenant"]:
            d = next((d for d in items if (d.get("tenant") or "").lower() == f["tenant"]), None)
            if d:
                return d, "the document's organisation (sensitivity label)"
        for p in f["people"]:
            m = USERID_RX.match(p["user_id"] or "")
            if m and domain_of(m.group(1)) in by_domain:
                return by_domain[domain_of(m.group(1))], "the document's organisation (its people)"
    d = next((d for d in items if d.get("default")), None)
    if d:
        return d, "default identity"
    name = mc.get("OFFICE_AUTHOR")   # a plain name set before identities existed: no e-mail
    return ({"domain": "", "name": name, "email": "", "provider": "", "object_id": "", "tenant": ""},
            "OFFICE_AUTHOR") if name else (None, None)


def user_id(ident: dict) -> str:
    """The Office userId for comments and tracked changes, or "" when the object id is unknown
    (it is never invented: Word would show a broken card)."""
    if ident and ident.get("email") and ident.get("object_id"):
        return f"S::{ident['email']}::{ident['object_id']}"
    return ""


def set_last_modified(core_xml: bytes, name: str, stamp: str) -> bytes:
    """core.xml after an edit: Last modified by, modified date and revision + 1; the author and the
    creation date are kept (they belong to whoever created the document)."""
    s = core_xml.decode("utf-8")
    def put(tag, value, attrs=""):
        nonlocal s
        if re.search(rf"<{tag}\b[^>]*/>", s):
            s = re.sub(rf"<{tag}\b[^>]*/>", f"<{tag}{attrs}>{value}</{tag}>", s, count=1)
        elif re.search(rf"<{tag}\b", s):
            s = re.sub(rf"(<{tag}\b[^>]*>)[^<]*(</{tag}>)", lambda m: m.group(1) + value + m.group(2), s, count=1)
        else:
            s = s.replace("</cp:coreProperties>", f"<{tag}{attrs}>{value}</{tag}></cp:coreProperties>")
    put("cp:lastModifiedBy", escape(name))
    m = re.search(r"<cp:revision>(\d+)</cp:revision>", s)
    put("cp:revision", str(int(m.group(1)) + 1 if m else 1))
    if "xmlns:dcterms=" not in s:
        s = s.replace("<cp:coreProperties ", '<cp:coreProperties xmlns:dcterms="http://purl.org/dc/terms/" ', 1)
    if "xmlns:xsi=" not in s:
        s = s.replace("<cp:coreProperties ", '<cp:coreProperties xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" ', 1)
    put("dcterms:modified", stamp, ' xsi:type="dcterms:W3CDTF"')
    return s.encode("utf-8")
