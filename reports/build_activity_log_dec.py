"""Activity log 29 Nov to 3 Dec 2026. Usage: python3 build_activity_log_dec.py <out.xlsx> <metrics.json>"""
import sys, json, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

OUT = sys.argv[1]
MET = json.load(open(sys.argv[2]))
SVC = {"Facebook": "facebook", "Instagram": "instagram", "LinkedIn": "linkedin"}
used = set()
TITLE = "DIGITAL MARKETER  -  SILAS  -  ACTIVITY LOG, 29 NOVEMBER TO 3 DECEMBER 2026"
SHEET = "Activity log 29 Nov-3 Dec"
UPDATED = "1 to 3 Dec"


def find(due, ch):
    """Match a Buffer post by channel and 'YYYY-MM-DDTHH:MM' due time."""
    hits = [m for m in MET if m["svc"] == SVC[ch] and m["due"] == due and m["id"] not in used]
    if len(hits) != 1:
        print("MATCH", due, ch, len(hits))
    if not hits:
        return None
    used.add(hits[0]["id"])
    return hits[0]["m"]


def metrics(m):
    """Impressions, engagements, clicks, metric note."""
    if m is None:
        return None, None, None, "No analytics in Buffer for this post"
    imp = m.get("impressions")
    note = None
    if imp is None and "views" in m:
        imp, note = m["views"], "Impressions = Instagram views"
    elif imp is None and "reach" in m:
        imp, note = m["reach"], "Impressions not reported, reach used"
    eng = sum(m.get(k) or 0 for k in ("reactions", "comments", "shares", "saves"))
    return imp, eng, m.get("clicks"), note


ALL = ("Facebook", "Instagram", "LinkedIn")
rows = []


def D(month, day):
    return dt.datetime(2026, month, day)


def post(month, day, time, desc, ctype, unit, aud, chans=ALL, note=None):
    due = f"2026-{month:02d}-{day:02d}T{time}"
    for c in chans:
        imp, eng, clk, mnote = metrics(find(due, c))
        full = "; ".join(x for x in (note, mnote) if x) or None
        rows.append([D(month, day), desc, c, ctype, unit, "Organic", aud, full, imp, eng, clk])


def task(month, day, desc, unit="Other", note=None):
    rows.append([D(month, day), desc, "Other", "Other", unit, None, None, note, None, None, None])


DIRECT_LI = "Posted directly on LinkedIn, text only"
FIRST_HELLO = ("Check: first version of Hello December. It was posted again at 5:57pm and these analytics stopped "
               "updating within hours, so it was probably deleted. Remove these rows if so")

# ---- Sunday 29 Nov: nothing in Buffer, nothing on the task list ----

# ---- Monday 30 Nov ----
post(11, 30, "09:14", "Cohort 49 - That smile, that pride: I did it! (graduation photos, starts 5 Dec)", "Carousel", "Main Certification", "HR professionals")
post(11, 30, "11:37", "HR Summit - Repost: Comfort A.'s Summit takeaways", "Text / message", "Other", "HR professionals", ("LinkedIn",), DIRECT_LI)
post(11, 30, "14:45", "HR Summit - Congratulations AmaliTech (Talent Acquisition, two years in a row)", "Text / message", "Other", "HR professionals", ("LinkedIn",), DIRECT_LI)
post(11, 30, "15:12", "HR Summit - Double recognition: VFS Global", "Carousel", "Other", "HR professionals", ("LinkedIn", "Instagram"))
post(11, 30, "23:10", "HR Summit - Thank you HRCI for your support", "Text / message", "Other", "HR professionals", ("LinkedIn",), DIRECT_LI)
task(11, 30, "Update LinkedIn leads", unit="Main Certification", note="Cohort 49 LinkedIn lead ad")
task(11, 30, "Write Summit blog for the website", note="Summit. Once it is live, add page views from Google Analytics")
task(11, 30, "Draft post-Summit voice-over script", note="Summit")
task(11, 30, "Prepare Cohort 49 digital marketing expense", unit="Main Certification")

# ---- Tuesday 1 Dec ----
post(12, 1, "09:47", "HR Summit - Double recognition: VFS Global", "Carousel", "Other", "HR professionals", ("Facebook",), "Same post as LinkedIn and Instagram on 30 Nov")
post(12, 1, "09:50", "Cohort 49 - Training kicks off this weekend (5 Dec)", "Flyer", "Main Certification", "HR professionals")
post(12, 1, "11:34", "HR Summit - Winner: Talent Acquisition Practitioner of the Year (AmaliTech)", "Carousel", "Other", "HR professionals")
post(12, 1, "13:35", "Hello December - Get Certified. Get Ahead!", "Flyer", "Main Certification", "General public", note=FIRST_HELLO)
post(12, 1, "17:57", "Hello December - Get Certified. Get Ahead!", "Flyer", "Main Certification", "General public")
post(12, 1, "18:57", "Certification - Dear HR: your journey to strategic leadership (swipe)", "Carousel", "Main Certification", "HR professionals", ("Facebook", "Instagram"))
task(12, 1, "Marketing and sales meeting")
task(12, 1, "Optimise Google Analytics", note="Website")
for i in range(1, 4):
    rows.append([D(12, 1), f"TikTok video {i} of 3", "TikTok", "Video", "Other", "Organic", "HR professionals",
                 "Check: add the video topic and unit. Not in Buffer, add TikTok numbers by hand", None, None, None])

# ---- Wednesday 2 Dec ----
rows.append([D(12, 2), "ACHR - Invite members to join the group", "SMS", "Text / message", "ACHR", "Organic", "Alumni",
             "Check: add how many members it went to", None, None, None])
task(12, 2, "Visit 3 companies", note="Check: add the company names")

# ---- Thursday 3 Dec: nothing in Buffer yet ----

# ---------- write ----------
wb = Workbook()
ws = wb.active
ws.title = SHEET
ws.sheet_view.showGridLines = False
F = lambda **k: Font(name="Arial", **k)
ws["A1"] = TITLE
ws["A1"].font = F(b=True, sz=12, color="FF1B2A4A")
ws["A2"] = ("Same columns as the tracker's activity log (row 63 onwards). Copy rows 5 down and paste into the next empty row "
            "of the Digital Marketer tab. Posts and analytics come from Buffer (updated " + UPDATED + "); tasks come from your list. "
            "Engagements = reactions + comments + shares (+ saves on Instagram). Clicks are only reported for Facebook. Rows marked 'Check' need a quick look.")
ws["A2"].font = F(sz=9, color="FF5B6180")
ws.merge_cells("A2:P2")
ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
ws.row_dimensions[2].height = 26

hdr = ["Date", "Activity / content description", "Channel / Platform", "Content type", "Unit", "Organic / Paid",
       "Target audience", "Impressions", "Engagements", "Clicks", "CTR %", "Leads", "Ad Spend ($)", "Cost / Lead",
       "Notes", "Kind (auto)"]
H = 4
thin = Side(style="thin", color="FFD6E0F2")
for i, h in enumerate(hdr, 1):
    c = ws.cell(H, i, h)
    c.font = F(b=True, sz=9, color="FFFFFFFF")
    c.fill = PatternFill("solid", fgColor="FF1B2A4A")
    c.alignment = Alignment(wrap_text=True, vertical="center")
ws.row_dimensions[H].height = 26

for n, r in enumerate(rows):
    R = H + 1 + n
    d, desc, ch, ct, unit, org, aud, note, imp, eng, clk = r
    vals = {1: d, 2: desc, 3: ch, 4: ct, 5: unit, 6: org, 7: aud, 8: imp, 9: eng, 10: clk, 15: note}
    for col in range(1, 17):
        c = ws.cell(R, col, vals.get(col))
        c.font = F(sz=8 if col == 16 else 9, color="FFB45309" if (col == 15 and note and "Check" in note) else "FF000000")
        c.alignment = Alignment(wrap_text=True, vertical="top")
        c.border = Border(bottom=thin)
    ws.cell(R, 1).number_format = "d/m/yyyy"
    ws.cell(R, 11, f'=IFERROR(J{R}/H{R},"")').number_format = "0.00%"
    ws.cell(R, 14, f'=IFERROR(M{R}/L{R},"")').number_format = "0.00"
    ws.cell(R, 16, f'=IF(C{R}="","",IF(OR(C{R}="Email",C{R}="SMS",C{R}="WhatsApp"),"Message","Post"))')
    if d.weekday() % 2 == 0:
        pass
last = H + len(rows)

lists = {
    "C": "Facebook,Instagram,LinkedIn,TikTok,X (Twitter),YouTube,WhatsApp,SMS,Email,Website / Blog,Google Ads,Other",
    "D": "Flyer,Educational flyer,Video,Carousel,Countdown post,Text / message,Email blast,Story,Picture,Other",
    "E": "Main Certification,Admin,ACHR,Mentorship,Consulting,Other",
    "F": "Organic,Paid / Boosted,Ad",
}
for col, l in lists.items():
    dv = DataValidation(type="list", formula1=f'"{l}"', allow_blank=True)
    dv.add(f"{col}{H+1}:{col}{last+50}")
    ws.add_data_validation(dv)

widths = dict(zip("ABCDEFGHIJKLMNOP", [11.4, 40, 14, 14, 16.5, 11, 18, 10.5, 11, 8, 8, 8, 10, 10, 34, 9]))
for k, v in widths.items():
    ws.column_dimensions[k].width = v
ws.freeze_panes = f"C{H+1}"
ws.auto_filter.ref = f"A{H}:P{last}"

# ---------- summary sheet ----------
s2 = wb.create_sheet("Summary")
s2.sheet_view.showGridLines = False
s2["A1"] = "Summary, 29 November to 3 December 2026"
s2["A1"].font = F(b=True, sz=12, color="FF1B2A4A")
from collections import Counter
cc = Counter(r[2] for r in rows if r[2] != "Other")
uc = Counter(r[4] for r in rows if r[2] != "Other")
tasks = sum(1 for r in rows if r[2] == "Other")
data = [("Posts by platform", None)] + sorted(cc.items(), key=lambda x: -x[1]) + [("Total posts", sum(cc.values())), (None, None),
        ("Posts by unit", None)] + sorted(uc.items(), key=lambda x: -x[1]) + [(None, None), ("Tasks (design, production, admin)", tasks)]
for i, (a, b) in enumerate(data, 3):
    s2.cell(i, 1, a).font = F(sz=10, b=(b is None or (a or "").startswith("Total")))
    s2.cell(i, 2, b).font = F(sz=10, b=(a or "").startswith("Total"))
s2.column_dimensions["A"].width = 34
s2.column_dimensions["B"].width = 10

for m in MET:
    if m["id"] not in used:
        print("UNUSED", m["due"], m["svc"], m["text"][:50])
wb.save(OUT)
print(len(rows), "rows;", dict(cc), dict(uc), "tasks", tasks)
