#!/usr/bin/env python3
"""selfcheck.py - the Claude HQ Self-Check Gate for this tracker, as code.

Run from the repo root after tools/sync_html.py and tools/gen_xlsx.py:
    python3 tools/selfcheck.py
Exits non-zero if any check fails. Needs node (for the JS syntax check),
openpyxl, and LibreOffice `soffice` (to recalculate the Excel formulas).
"""
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
D = json.loads((ROOT / "tools" / "tracker_data.json").read_text(encoding="utf-8"))
HTML = (ROOT / "index.html").read_text(encoding="utf-8")
MD = (ROOT / "Serenity_Drug_Kits_Tracker_Summary.md").read_text(encoding="utf-8")
XLSX = ROOT / "Serenity_Drug_Kits_Tracker.xlsx"
V = D["tracker"]["version"]
STATUS = {"done": "Done", "progress": "In Progress", "notstarted": "Not Started"}
RANGES = {"VC": (95, 100), "HC": (80, 94), "MC": (60, 79), "SP": (40, 59), "LC": (0, 39)}
# Allowed media: only what was already in the repo before v2.0.
MEDIA_ALLOWED = {
    "Botswana Team": {
        "00003008-PHOTO-2026-10-13-16-59-25.jpg", "00003009-DrugTestKit_PriceList.docx",
        "00003010-Serenity marketing brochure.pdf", "00003011-VIDEO-2026-10-14-07-18-35.mp4",
        "00003017-28 Panel Cup List.docx", "00003021-Botswana Serenity_Drug_Test_Kits_.docx",
        "00003022-Pricing_Per Panel.docx", "00003023-Botswana_Drug_Test_Kit_Proposal.pdf",
    }
}

results = []


def check(name, ok, detail=""):
    results.append((ok, name, detail))


def js_blocks(html):
    return re.findall(r"<script>\n(.*?)</script>", html, flags=re.S)


# 1. JS syntax (main engine + Listen bar)
blocks = js_blocks(HTML)
ok = len(blocks) >= 2 and shutil.which("node") is not None
errs = []
for i, b in enumerate(blocks):
    with tempfile.NamedTemporaryFile("w", suffix=".js", delete=False, encoding="utf-8") as f:
        f.write(b)
    r = subprocess.run(["node", "--check", f.name], capture_output=True, text=True)
    if r.returncode:
        ok = False
        errs.append(f"block {i}: {r.stderr.strip().splitlines()[-1] if r.stderr else 'error'}")
check("JS syntax (node --check)", ok, f"{len(blocks)} script blocks" + ("; " + "; ".join(errs) if errs else ""))

# 2. Version in every spot
spots = {
    "comment": re.search(r"<!-- TRACKER VERSION: ([0-9.]+)", HTML),
    "meta": re.search(r'<meta name="tracker-version" content="([0-9.]+)">', HTML),
    "badge": re.search(r'id="version-badge">v([0-9.]+)<', HTML),
    "footer": re.search(r'id="version-tag">v([0-9.]+)<', HTML),
    "TRACKER const": re.search(r'const TRACKER = \{[^}]*"version": "([0-9.]+)"', HTML, flags=re.S),
}
found = {k: (m.group(1) if m else None) for k, m in spots.items()}
no_hardcoded = not re.search(r'v1\.[0-9]"|Tracker version: 1\.', HTML)
check("Version threaded everywhere", all(v == V for v in found.values()) and no_hardcoded and f"v{V}" in MD,
      f"v{V}: " + ", ".join(f"{k}={v}" for k, v in found.items()))

# 3. HTML data == JSON data
m = re.search(r"const PROJECTS = (\[.*?\]);\n// DATA:END", HTML, flags=re.S)
html_projects = json.loads(m.group(1).replace("<\\/", "</")) if m else None
check("Dashboard data matches the data file", html_projects == D["projects"],
      f"{len(D['projects'])} groups, {sum(len(p['tasks']) for p in D['projects'])} tasks")

# 4. Excel matches JSON, and formulas compute the same totals
wb = openpyxl.load_workbook(XLSX)
ts = wb["Tasks"]
x_rows = [r for r in ts.iter_rows(min_row=6, values_only=True) if r[0]]
j_rows = [(p["name"], t[0], STATUS[t[2]], t[4]["p"]) for p in D["projects"] for t in p["tasks"]]
check("Excel tasks match (name, task, status, confidence)",
      [(r[0], r[1], r[3], r[6]) for r in x_rows] == j_rows, f"{len(x_rows)} task rows")
recalc_ok, recalc_detail = False, "soffice not found"
if shutil.which("soffice"):
    out = Path(tempfile.mkdtemp())
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", str(out), str(XLSX)],
                   capture_output=True, timeout=180)
    rc = openpyxl.load_workbook(out / XLSX.name, data_only=True)["Dashboard"]
    n_tasks = len(j_rows)
    want = {"B30": len(D["projects"]), "B31": n_tasks,
            "B32": sum(1 for r in j_rows if r[2] == "Done"),
            "B33": sum(1 for r in j_rows if r[2] == "In Progress"),
            "B34": sum(1 for r in j_rows if r[2] == "Not Started"),
            "B38": sum(1 for p in D["projects"] if p["caution"]),
            "B40": sum(1 for r in j_rows if r[3] < 80)}
    got = {k: rc[k].value for k in want}
    per_group = [(rc.cell(row=5 + i, column=1).value, rc.cell(row=5 + i, column=4).value)
                 for i in range(len(D["projects"]))]
    want_pg = [(p["name"], len(p["tasks"])) for p in D["projects"]]
    recalc_ok = got == want and per_group == want_pg
    recalc_detail = f"recalculated: {got}"
check("Excel formulas recalculate to the right totals", recalc_ok, recalc_detail)

# 5. Summary covers every group and the same totals
n_done = sum(1 for r in j_rows if r[2] == "Done")
n_prog = sum(1 for r in j_rows if r[2] == "In Progress")
n_ns = sum(1 for r in j_rows if r[2] == "Not Started")
heads = all(f"## {p['name']}" in MD for p in D["projects"])
totals = f"{len(j_rows)} tasks: {n_done} done, {n_prog} in progress, {n_ns} not started" in MD
check("Summary covers every group with matching totals", heads and totals,
      f"{len(j_rows)} tasks: {n_done}/{n_prog}/{n_ns}")

# 6. Confidence on every task, in range, with evidence
bad = [t[0][:40] for p in D["projects"] for t in p["tasks"]
       if len(t) < 5 or t[4]["c"] not in RANGES
       or not (RANGES[t[4]["c"]][0] <= t[4]["p"] <= RANGES[t[4]["c"]][1]) or not t[4]["why"].strip()]
check("Confidence label, % and evidence on every task", not bad, "; ".join(bad) or "all in range")

# 7. Caution groups explain themselves
missing = [p["name"] for p in D["projects"] if p["caution"] and (not p["cautionText"] or not p["notes"])]
check("Every caution flag has banner text and a reviewer note", not missing, ", ".join(missing) or
      f"{sum(p['caution'] for p in D['projects'])} flagged")

# 8. Privacy scan of the public files
texts = {"index.html": HTML, "summary": MD,
         "xlsx": "\n".join(str(c) for ws in wb for row in ws.iter_rows(values_only=True) for c in row if c)}
leaks = []
for name, txt in texts.items():
    scan = re.sub(r"https://chat\.whatsapp\.com/\S+", "", txt)
    scan = re.sub(r"<script>\n\(\(\) => \{.*?</script>", "", scan, flags=re.S)
    for mm in re.finditer(r"\+?\d[\d \-]{7,}\d", scan):
        if len(re.sub(r"\D", "", mm.group())) >= 9:
            leaks.append(f"{name}: number {mm.group()}")
    for mm in re.finditer(r"[\w.+-]+@[\w-]+\.[\w.]+", scan):
        if mm.group() != "mdadmin@sahpra.org.za":
            leaks.append(f"{name}: email {mm.group()}")
media = ROOT / "Media"
extra = []
if media.exists():
    for f in media.rglob("*"):
        if f.is_file() and f.name != ".DS_Store" and f.name not in MEDIA_ALLOWED.get(f.parent.name, set()):
            extra.append(str(f.relative_to(ROOT)))
check("Privacy: no phone numbers, account numbers, private emails or new media in public files",
      not leaks and not extra, "; ".join(leaks + extra) or "clean")

# 9. Read-aloud
bar = "Read-aloud bar v1.0" in HTML and "#ra-bar { --accent: var(--gold)" in HTML
noread = 'class="table-scroll no-read"' in HTML and 'class="hq-check no-read"' in HTML
mp3 = len(list(ROOT.glob("Serenity_Briefing_0*.mp3"))) >= 1
check("Read-aloud: Listen bar themed, tables skipped, MP3 briefing present", bar and noread and mp3,
      f"bar={bar} no-read={noread} mp3={mp3}")

# 10. Markup balance
check("Markup balance (<div> vs </div>)", HTML.count("<div") == HTML.count("</div>"),
      f"{HTML.count('<div')} / {HTML.count('</div>')}")

# 11. Matokipedo footer (required on every Ed document)
MK = "Live infrastructure monitoring by"
mk_html = "MATOKIPEDO FOOTER" in HTML and MK in HTML and "#D4A93A" in HTML
mk_md = MK in MD and "Matokipedo" in MD and "assets/matokipedo-logo.png" in MD
mk_xlsx = any(MK in str(c.value) for c in wb["Read Me"]["A"] if c.value) and all(
    "Matokipedo" in (ws.oddFooter.center.text or "") for ws in wb)
mk_logo = (ROOT / "assets" / "matokipedo-logo.png").exists()
check("Matokipedo footer on dashboard, summary, Excel (+ logo asset)", mk_html and mk_md and mk_xlsx and mk_logo,
      f"html={mk_html} summary={mk_md} xlsx={mk_xlsx} logo={mk_logo}")

width = max(len(n) for _, n, _ in results)
for ok, name, detail in results:
    print(f"{'PASS' if ok else 'FAIL'}  {name.ljust(width)}  {detail}")
failed = sum(1 for ok, _, _ in results if not ok)
print(f"\n{len(results) - failed}/{len(results)} checks passed")
sys.exit(1 if failed else 0)
