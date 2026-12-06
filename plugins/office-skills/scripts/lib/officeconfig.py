"""Safe reader/writer for the office-skills user configuration (Python side).

Same rules as config.sh: the file is parsed (KEY=value), never executed; only
whitelisted keys; environment variables win. Standard library only.
"""
import os
import re
import tempfile
from pathlib import Path

KEY_RE = re.compile(r"^(OFFICE|CONVERT|WORD|SHEETS|SLIDES|PDF|ACCEPTED_LIMITATIONS|SETUP_DONE)_[A-Z0-9_]+$")


def config_dir() -> Path:
    base = os.environ.get("XDG_CONFIG_HOME") or str(Path.home() / ".config")
    return Path(base) / "claude-office-skills"


def config_file() -> Path:
    env = os.environ.get("OFFICE_SKILLS_CONFIG")
    return Path(env) if env else config_dir() / "config.env"


def _parse(path: Path) -> dict:
    out = {}
    if not path.is_file():
        return out
    for raw in path.read_text(encoding="utf-8").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        k, v = k.strip(), v.strip()
        if not KEY_RE.match(k):
            continue
        if len(v) >= 2 and v[0] == v[-1] and v[0] in "\"'":
            v = v[1:-1]
        if v.startswith("~/"):
            v = str(Path.home() / v[2:])
        out[k] = v
    return out


def get(key: str, default: str = "") -> str:
    if not KEY_RE.match(key):
        return default
    if key in os.environ:
        return os.environ[key]
    return _parse(config_file()).get(key, default)


def all_values() -> dict:
    return _parse(config_file())


def set_value(key: str, value: str | None) -> None:
    """Set (or with value=None remove) KEY, preserving the other lines. Atomic write."""
    if not KEY_RE.match(key):
        raise ValueError(f"key not allowed: {key}")
    if value is not None and ("\n" in value or "\r" in value):
        raise ValueError("value must be a single line")
    path = config_file()
    path.parent.mkdir(parents=True, exist_ok=True)
    lines = path.read_text(encoding="utf-8").splitlines() if path.is_file() else [
        "# claude-office-skills configuration. KEY=value; this file is parsed, never executed."]
    out, done = [], False
    for line in lines:
        k = line.split("=", 1)[0].strip() if "=" in line and not line.lstrip().startswith("#") else None
        if k == key:
            if value is not None and not done:
                out.append(f'{key}="{value}"')
                done = True
            continue
        out.append(line)
    if value is not None and not done:
        out.append(f'{key}="{value}"')
    fd, tmp = tempfile.mkstemp(dir=path.parent, prefix=".config.env.")
    with os.fdopen(fd, "w", encoding="utf-8") as fh:
        fh.write("\n".join(out) + "\n")
    os.chmod(tmp, 0o600)
    os.replace(tmp, path)
