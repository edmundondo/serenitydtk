#!/usr/bin/env python3
"""sync_html.py - write tools/tracker_data.json into index.html.

Replaces everything between `// DATA:BEGIN` and `// DATA:END` with the
TRACKER, HQ_CHECK and PROJECTS constants, and sets the version in the
<!-- TRACKER VERSION --> comment and the tracker-version meta tag, so the
version lives in one place (the JSON) instead of six.

Usage (from the repo root):  python3 tools/sync_html.py
"""
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "tools" / "tracker_data.json"
HTML = ROOT / "index.html"


def js_const(name, value):
    text = json.dumps(value, ensure_ascii=False, indent=2)
    return f"const {name} = " + text.replace("</", "<\\/") + ";"


def main():
    d = json.loads(DATA.read_text(encoding="utf-8"))
    t = d["tracker"]
    v = t["version"]
    block = "\n".join([
        "// DATA:BEGIN",
        js_const("TRACKER", {"title": t["title"], "version": v, "synced": t["synced"]}),
        js_const("HQ_CHECK", d.get("hq_check", {"items": []})),
        js_const("PROJECTS", d["projects"]),
        "// DATA:END",
    ])
    s = HTML.read_text(encoding="utf-8")
    if s.count("// DATA:BEGIN") != 1 or s.count("// DATA:END") != 1:
        sys.exit("DATA markers missing or duplicated in index.html")
    s = re.sub(r"// DATA:BEGIN.*?// DATA:END", lambda _: block, s, flags=re.S)
    s, n1 = re.subn(r"<!-- TRACKER VERSION: [0-9.]+", f"<!-- TRACKER VERSION: {v}", s)
    s, n2 = re.subn(r'<meta name="tracker-version" content="[0-9.]+">',
                    f'<meta name="tracker-version" content="{v}">', s)
    s, n3 = re.subn(r'(id="version-badge">)v[0-9.]+(<)', rf"\g<1>v{v}\2", s)
    s, n4 = re.subn(r'(id="version-tag">)v[0-9.]+(<)', rf"\g<1>v{v}\2", s)
    if (n1, n2, n3, n4) != (1, 1, 1, 1):
        sys.exit(f"version markers not found exactly once: {(n1, n2, n3, n4)}")
    HTML.write_text(s, encoding="utf-8")
    n_tasks = sum(len(p["tasks"]) for p in d["projects"])
    print(f"index.html synced: v{v}, {len(d['projects'])} groups, {n_tasks} tasks")


if __name__ == "__main__":
    main()
