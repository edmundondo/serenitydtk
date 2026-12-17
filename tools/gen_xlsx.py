#!/usr/bin/env python3
"""gen_xlsx.py - build Serenity_Drug_Kits_Tracker.xlsx from tools/tracker_data.json.

Layout follows the WBD convention: Read Me / Groups / Tasks / Status Updates /
Contacts / Reviewer Notes / Dashboard, header at row 4, a grey example row at
row 5, real data from row 6. The Dashboard is formulas only. v2.0 adds the
Claude HQ items: a Confidence column set on Tasks and an HQ Check tab.

Usage (from the repo root):  python3 tools/gen_xlsx.py
Needs openpyxl (pip install openpyxl).
"""
import json
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent.parent
DATA = json.loads((ROOT / "tools" / "tracker_data.json").read_text(encoding="utf-8"))
OUT = ROOT / "Serenity_Drug_Kits_Tracker.xlsx"

HEAD_FILL = PatternFill("solid", start_color="128C7E", end_color="128C7E")
HEAD_FONT = Font(bold=True, color="FFFFFF")
EX_FILL = PatternFill("solid", start_color="F0F0F0", end_color="F0F0F0")
EX_FONT = Font(color="888888", italic=True)
WRAP = Alignment(wrap_text=True, vertical="top")
STATUS = {"done": "Done", "progress": "In Progress", "notstarted": "Not Started"}
CONF = {"VC": "Virtually Certain", "HC": "Highly Confident", "MC": "Moderately Confident",
        "SP": "Speculative", "LC": "Low Confidence"}
GROUP_ROWS = (6, 25)   # 20 group slots
TASK_ROWS = (6, 79)    # 74 task slots


def sheet(wb, title, intro, headers, widths, example):
    ws = wb.create_sheet(title)
    ws["A1"] = intro[0]
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = intro[1]
    ws["A2"].font = Font(italic=True, color="555555")
    for c, (h, w) in enumerate(zip(headers, widths), 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.alignment = HEAD_FONT, HEAD_FILL, WRAP
        ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = w
    for c, v in enumerate(example, 1):
        cell = ws.cell(row=5, column=c, value=v)
        cell.font, cell.fill = EX_FONT, EX_FILL
    ws.freeze_panes = "A5"
    return ws


def put_rows(ws, rows, start=6):
    for r, row in enumerate(rows, start):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v).alignment = WRAP


MK_TEXT = "Live infrastructure monitoring by Matokipedo"
MK_LOGO = ROOT / "assets" / "matokipedo-logo.png"


def add_matokipedo_footer(wb, readme, row):
    """Matokipedo footer (required on every Ed document): logo + text on a dark
    band at the end of Read Me, and the same line in every sheet's print footer."""
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    dark = PatternFill("solid", start_color="16171C", end_color="16171C")
    readme.row_dimensions[row].height = 36
    cell = readme.cell(row=row, column=1)
    cell.value = CellRichText(
        TextBlock(InlineFont(color="9A9CA5", sz=13), "            Live infrastructure monitoring by "),
        TextBlock(InlineFont(color="D4A93A", sz=13, b=True), "Matokipedo"))
    cell.fill = dark
    cell.alignment = Alignment(vertical="center")
    if MK_LOGO.exists():
        from openpyxl.drawing.image import Image as XLImage
        img = XLImage(str(MK_LOGO))
        img.width = img.height = 40
        readme.add_image(img, f"A{row}")
    for ws in wb.worksheets:
        ws.oddFooter.center.text = 'Live infrastructure monitoring by &"-,Bold"Matokipedo'
        ws.oddFooter.center.color = "9A9CA5"


def main():
    t = DATA["tracker"]
    projects = DATA["projects"]
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # ---- Read Me ----
    rm = wb.create_sheet("Read Me")
    rm.column_dimensions["A"].width = 110
    rm["A1"] = f"{t['title']} — WAGPM · v{t['version']} · synced {t['synced']}"
    rm["A1"].font = Font(bold=True, size=16)
    lines = [
        "Tracks the WhatsApp groups behind the VivaChek drug/screening test kit business:",
        "South Africa (Serenity), Botswana (2026 Botswana Team) and Zimbabwe (SCREENING ALLIANCE).",
        f"Source: {t['source_note']}.",
        "",
        "Tabs:",
        "  Groups          one row per tracked WhatsApp group, with where it stands now",
        "  Tasks           one row per action item, with a confidence rating and the evidence behind it",
        "  Status Updates  dated narrative updates per group",
        "  Contacts        people involved, by group (no phone numbers or bank details: the repo is public)",
        "  Reviewer Notes  caution notes and reviews",
        "  Dashboard       formulas only, never type into it",
        "  HQ Check        the Claude HQ self-check this build passed",
        "",
        "Row 5 on each data tab is a grey example row outside the counted ranges. Real data starts at row 6.",
        f"Capacity: groups rows {GROUP_ROWS[0]}–{GROUP_ROWS[1]}, tasks rows {TASK_ROWS[0]}–{TASK_ROWS[1]}.",
        "Confidence scale: Virtually Certain 95%+ · Highly Confident 80–95% · Moderately Confident 60–80% ·",
        "Speculative 40–60% · Low Confidence below 40%.",
        "",
        "Built by tools/gen_xlsx.py from tools/tracker_data.json; index.html is built from the same file",
        "by tools/sync_html.py, and tools/selfcheck.py proves the three deliverables agree.",
    ]
    for i, line in enumerate(lines, 3):
        rm.cell(row=i, column=1, value=line)

    # ---- Groups ----
    gs = sheet(wb, "Groups", ("WhatsApp Groups", "One row per group. 'Group Name' must match exactly on every other tab."),
               ["Group Name", "Aliases", "Purpose", "Priority", "Caution?", "WhatsApp Link", "Now", "Last Activity", "Caution Note"],
               [24, 22, 60, 10, 10, 34, 46, 13, 60],
               ["Example Group 🌍", "Example", "One dense sentence on what's being done.", "medium", "No",
                "https://chat.whatsapp.com/EXAMPLE", "Where it stands now.", "1/1/26", ""])
    put_rows(gs, [[p["name"], ", ".join(p["aliases"]), p["purpose"], p["priority"],
                   "Yes" if p["caution"] else "No", p["whatsappLink"] or "", p["status"],
                   p["lastActivity"], p["cautionText"]] for p in projects])
    g0, g1 = GROUP_ROWS
    for rng, opts in ((f"D{g0}:D{g1}", '"high,medium,low"'), (f"E{g0}:E{g1}", '"Yes,No"')):
        dv = DataValidation(type="list", formula1=opts, allow_blank=True)
        gs.add_data_validation(dv)
        dv.add(rng)

    # ---- Tasks ----
    ts = sheet(wb, "Tasks", ("Tasks & Action Items", "One row per action item spotted in a group chat, with how sure we are of its status."),
               ["Group Name", "Task", "Owner", "Status", "Notes", "Confidence", "Confidence %", "Evidence"],
               [22, 48, 28, 13, 55, 20, 12, 42],
               ["Example Group 🌍", "Example task description", "Example Owner", "In Progress",
                "Example note with date.", "Highly Confident", 85, "What was checked"])
    rows = []
    for p in projects:
        for task, owner, status, notes, cf in p["tasks"]:
            rows.append([p["name"], task, owner, STATUS[status], notes, CONF[cf["c"]], cf["p"], cf["why"]])
    put_rows(ts, rows)
    k0, k1 = TASK_ROWS
    for rng, opts in ((f"D{k0}:D{k1}", '"Not Started,In Progress,Done"'),
                      (f"F{k0}:F{k1}", '"' + ",".join(CONF.values()) + '"')):
        dv = DataValidation(type="list", formula1=opts, allow_blank=True)
        ts.add_data_validation(dv)
        dv.add(rng)

    # ---- Status Updates ----
    su = sheet(wb, "Status Updates", ("Status Updates Log", "Dated log of notable updates per group."),
               ["Group Name", "Date", "Update"], [24, 12, 100],
               ["Example Group 🌍", "1/1/26", "Example status update text."])
    put_rows(su, DATA["status_updates"])

    # ---- Contacts ----
    co = sheet(wb, "Contacts", ("Key Contacts", "Who is involved, by group. Phone numbers and bank details stay in WhatsApp, not here."),
               ["Group Name", "Name", "Role", "Notes"], [24, 30, 40, 60],
               ["Example Group 🌍", "Example Name", "Example Role", "Example note."])
    put_rows(co, DATA["contacts"])

    # ---- Reviewer Notes ----
    rn = sheet(wb, "Reviewer Notes", ("Reviewer Notes", "Caution notes and reviews. Every flagged group has a row here."),
               ["Group Name", "Reviewer", "Date", "Note"], [24, 22, 12, 100],
               ["Example Group 🌍", "Example Reviewer", "1/1/26", "Example reviewer note."])
    put_rows(rn, [[p["name"], n["author"], n["date"], n["text"]] for p in projects for n in p["notes"]])

    # ---- Dashboard (formulas only) ----
    db = wb.create_sheet("Dashboard")
    db["A1"] = f"{t['title']} — Summary"
    db["A1"].font = Font(bold=True, size=16)
    db["A2"] = "Formulas only, calculated from the Groups and Tasks tabs. Do not type here."
    db["A2"].font = Font(italic=True, color="555555")
    heads = ["Group", "Priority", "Caution?", "Tasks", "Done", "In Progress", "Not Started", "% Done", "Below 80% sure", "Last Activity"]
    for c, h in enumerate(heads, 1):
        cell = db.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.alignment = HEAD_FONT, HEAD_FILL, WRAP
    for col, w in zip("ABCDEFGHIJ", [28, 10, 10, 8, 8, 12, 12, 9, 14, 13]):
        db.column_dimensions[col].width = w
    T = f"Tasks!$A${k0}:$A${k1}"
    S = f"Tasks!$D${k0}:$D${k1}"
    P = f"Tasks!$G${k0}:$G${k1}"
    for i in range(g1 - g0 + 1):     # dashboard rows 5..24 mirror Groups rows 6..25
        r, g = 5 + i, g0 + i
        blank = f'Groups!A{g}=""'
        db.cell(row=r, column=1, value=f'=IF({blank},"",Groups!A{g})')
        db.cell(row=r, column=2, value=f'=IF({blank},"",Groups!D{g})')
        db.cell(row=r, column=3, value=f'=IF({blank},"",Groups!E{g})')
        db.cell(row=r, column=4, value=f'=IF({blank},"",COUNTIF({T},Groups!A{g}))')
        db.cell(row=r, column=5, value=f'=IF({blank},"",COUNTIFS({T},Groups!A{g},{S},"Done"))')
        db.cell(row=r, column=6, value=f'=IF({blank},"",COUNTIFS({T},Groups!A{g},{S},"In Progress"))')
        db.cell(row=r, column=7, value=f'=IF({blank},"",COUNTIFS({T},Groups!A{g},{S},"Not Started"))')
        db.cell(row=r, column=8, value=f'=IF({blank},"",IFERROR(E{r}/D{r},0))').number_format = "0%"
        db.cell(row=r, column=9, value=f'=IF({blank},"",COUNTIFS({T},Groups!A{g},{P},"<80"))')
        db.cell(row=r, column=10, value=f'=IF({blank},"",Groups!H{g})')
    metrics = [
        ("Total groups", f"=COUNTA(Groups!A{g0}:A{g1})"),
        ("Total tasks", f"=COUNTA(Tasks!A{k0}:A{k1})"),
        ("Tasks done", f'=COUNTIF(Tasks!D{k0}:D{k1},"Done")'),
        ("Tasks in progress", f'=COUNTIF(Tasks!D{k0}:D{k1},"In Progress")'),
        ("Tasks not started", f'=COUNTIF(Tasks!D{k0}:D{k1},"Not Started")'),
        ("High priority groups", f'=COUNTIF(Groups!D{g0}:D{g1},"high")'),
        ("Medium priority groups", f'=COUNTIF(Groups!D{g0}:D{g1},"medium")'),
        ("Low priority groups", f'=COUNTIF(Groups!D{g0}:D{g1},"low")'),
        ("Groups flagged caution", f'=COUNTIF(Groups!E{g0}:E{g1},"Yes")'),
        ("% tasks done", "=IFERROR(B32/B31,0)"),
        ("Tasks rated below 80% sure", f'=COUNTIF(Tasks!G{k0}:G{k1},"<80")'),
    ]
    db["A29"], db["B29"] = "Metric", "Value"
    for c in ("A29", "B29"):
        db[c].font, db[c].fill = HEAD_FONT, HEAD_FILL
    for i, (label, f) in enumerate(metrics, 30):
        db.cell(row=i, column=1, value=label)
        db.cell(row=i, column=2, value=f)
    db["B39"].number_format = "0%"

    # ---- HQ Check ----
    hq = wb.create_sheet("HQ Check")
    hq["A1"] = f"Claude HQ self-check · v{t['version']} · {t['synced']}"
    hq["A1"].font = Font(bold=True, size=14)
    hq["A2"] = "The gate this build had to pass before Ed saw it (WBD skill v2.0 + skill-standard)."
    hq["A2"].font = Font(italic=True, color="555555")
    for c, (h, w) in enumerate(zip(["Result", "Check", "Detail"], [10, 34, 100]), 1):
        cell = hq.cell(row=4, column=c, value=h)
        cell.font, cell.fill = HEAD_FONT, HEAD_FILL
        hq.column_dimensions[openpyxl.utils.get_column_letter(c)].width = w
    items = DATA.get("hq_check", {}).get("items", [])
    put_rows(hq, [["Pass" if r == "pass" else "Open", label, detail] for r, label, detail in items], start=5)
    tail = 6 + len(items)
    for i, line in enumerate(DATA.get("hq_check", {}).get("audit_note", []), tail):
        hq.cell(row=i, column=2, value=line).alignment = WRAP
        hq.merge_cells(start_row=i, start_column=2, end_row=i, end_column=3)

    add_matokipedo_footer(wb, rm, 3 + len(lines) + 1)
    wb.save(OUT)
    print(f"wrote {OUT.name}: {len(projects)} groups, {len(rows)} tasks")


if __name__ == "__main__":
    main()
