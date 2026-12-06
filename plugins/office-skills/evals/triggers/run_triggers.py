#!/usr/bin/env python3
"""run_triggers.py [QUERIES.json] [-j N] [--only SKILL] [--out RESULTS.json]

Activation test for the plugin's skills, as installed: each query goes to a fresh `claude -p` in a
temporary folder holding an empty placeholder for every file the query names (so Claude finds them
instead of searching), with Bash/Write/Edit disallowed, and the first skills Claude invokes are
recorded. The run is stopped at the first skill call or after five tool calls.

A query with "expect": "<skill>" passes when the first skill invoked is office-skills:<skill>
(another skill first - e.g. a built-in one - is a lost competition); "expect": "none" passes when no
office-skills skill is invoked. These are real, billed model runs (~0.1-0.3 USD each).
"""
import argparse
import json
import re
import subprocess
import sys
import tempfile
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

PLUGIN = "office-skills"


def one(query, timeout=150):
    with tempfile.TemporaryDirectory(prefix="trig-") as d:
        for name in re.findall(r"[\w./-]+\.(?:pdf|docx|dotx|odt|xlsx|xls|csv|pptx|potx|md|m4a|png|jpg|html)\b", query):
            f = Path(d) / name.lstrip("/")
            f.parent.mkdir(parents=True, exist_ok=True)
            f.touch()
        p = subprocess.Popen(["claude", "-p", query, "--output-format", "stream-json", "--verbose",
                              "--max-turns", "6", "--disallowedTools", "Bash", "Write", "Edit", "NotebookEdit"],
                             cwd=d, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True)
        skills, tools, cost, end = [], [], None, time.time() + timeout
        try:
            for line in p.stdout:
                try:
                    m = json.loads(line)
                except ValueError:
                    continue
                if m.get("type") == "assistant":
                    for c in m["message"].get("content", []):
                        if c.get("type") == "tool_use":
                            tools.append(c["name"])
                            if c["name"] == "Skill":
                                skills.append(c["input"].get("skill", ""))
                if m.get("type") == "result":
                    cost = m.get("total_cost_usd")
                if skills or len(tools) >= 5 or m.get("type") == "result" or time.time() > end:
                    break
        finally:
            p.kill()
            p.wait()
    return {"skills": skills, "tools": tools, "cost": cost}


def verdict(expect, skills):
    ours = [s for s in skills if s.startswith(PLUGIN + ":")]
    if expect == "none":
        return not ours
    return bool(skills) and skills[0] == f"{PLUGIN}:{expect}"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("queries", nargs="?", default=str(Path(__file__).with_name("queries.json")))
    ap.add_argument("-j", type=int, default=4)
    ap.add_argument("--only")
    ap.add_argument("--out")
    a = ap.parse_args()
    qs = json.loads(Path(a.queries).read_text(encoding="utf-8"))
    if a.only:
        qs = [q for q in qs if q["expect"] in a.only.split(",")]
    with ThreadPoolExecutor(a.j) as ex:
        res = list(ex.map(lambda q: {**q, **one(q["query"])}, qs))
    for r in res:
        r["pass"] = verdict(r["expect"], r["skills"])
    by = {}
    for r in res:
        b = by.setdefault(r["expect"], [0, 0]); b[0] += r["pass"]; b[1] += 1
        if not r["pass"]:
            print(f"MISS expect={r['expect']} got={r['skills'] or r['tools']} :: {r['query'][:90]}")
    for k, (ok, n) in sorted(by.items()):
        print(f"{k:15s} {ok}/{n}")
    total = sum(r["pass"] for r in res)
    print(f"TOTAL {total}/{len(res)}  cost~{sum(r['cost'] or 0 for r in res):.2f} USD (partial runs report no cost)")
    if a.out:
        Path(a.out).write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    return 0 if total == len(res) else 1


if __name__ == "__main__":
    sys.exit(main())
