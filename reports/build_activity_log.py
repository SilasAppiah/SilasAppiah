import sys, json, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

OUT = sys.argv[1]
MET = json.load(open(sys.argv[2]))
KEYS = {
    "Certification - HR Decoder info session": "IT'S TODAY",
    "Facebook photo set": "12:19",
    "Certification - HR Decoder: Certified to Lead": "HR Decoder: Certified to Lead",
    "Happy birthday - Esther": "Happy Birthday to Esther",
    "HR Summit - This Friday, 5 Days": "5 DAYS TO GO",
    "Cohort 49 - 3 Weeks": "3 WEEKS TO GO",
    "HR Summit - Big ideas": "Big ideas deserve",
    "HR Summit - Attendee Spotlight": "Attendee Spotlight",
    "Facebook photo (2:01pm)": "14:01",
    "HR Summit - It's This Friday": "IT'S THIS FRIDAY!",
    "Facebook photo (12:21pm)": "12:21",
    "Certification - Do you recognise": "Do you recognise anyone",
    "HR Summit - Tomorrow": "Months of preparation",
    "Graduation & Induction Ceremony": "Graduation & Induction Ceremony",
    "HR Summit live - The atmosphere": "The atmosphere is set",
    "HR Summit live - Welcome address": "Welcome Address",
    "HR Summit live - Keynote: Kojo": "Challenge from keynote",
    "HR Summit live - Regional keynote": "Keynote Address by",
    "HR Summit live - Panel 1": "1st Panel",
    "HR Summit live - Panel 2": "2nd Panel",
    "Congratulations - Dr. Amy": "Amy Dufrane",
    "HR Summit - Thank you for making": "THANK YOU FOR MAKING IT HAPPEN",
    "Facebook video (4:50pm)": "16:50",
    "Cohort 49 - Your next career milestone": "Your next career milestone",
    "Facebook photo album (13 photos": "06:05",
    "Graduation - Clack It!": "CLACK IT!",
    "Facebook photo (6:40am)": "06:40",
    "Graduation - Congratulations ladies": "Congratulations ladies",
    "Facebook video (6:57am)": "06:57",
    "HR Summit - Congratulations GCB": "GCB Bank",
    "HR Summit - Congratulations Leroy": "Leroy Botchey",
    "Graduation - Graduating in class": "Graduating in class",
    "Facebook photo (4:42pm)": "16:42@",
    "Facebook video (8:59am)": "08:59",
    "Graduation - A proud day": "A proud day for us",
    "HR Summit - Thank you to our sponsors": "BELIEVING IN THE VISION",
    "HR Summit - Congratulations Hollard Ghana": "Congratulations @Hollard Ghana",
    "HR Summit - Winner: HR Excellence in Insurance": "HR Excellence in Insurance",
    "Certification - Candidate Spotlight: Sneha": "SNEHA SINGH",
    "HR Summit - Winner: HR Excellence in Agriculture": "Olam Agri",
    "Congratulations - Matilda": "Matilda Koramah",
    "Congratulations - Crysbel": "Crysbel Walters",
    "HR Summit - Thank you Raphael": "Raphael Otutey Blaboe",
    "HR Summit - Double winner: Vivo": "VIVO",
    "HR Summit - Thank-you visit to Kojo": "A little appreciation",
    "Congratulations - Dorcas": "Dorcas Okantey",
    "Congratulations - Emmanuella": "Emmanuella Sekyi",
    "Congratulations - Charlotte": "Charlotte Owusu Ansah",
    "Congratulations - Hannah": "Hannah Tiwaa Boateng",
    "ACHR - Welcome Gracey": "Gracey Lartey",
    "Cohort 49 - It starts next weekend": "IT STARTS NEXT WEEKEND",
    "Facebook photo album (8 photos": "09:21",
    "Graduation - Congratulations Grace": "A proud moment for the HRCC family",
}
SVC = {"Facebook": "facebook", "Instagram": "instagram", "LinkedIn": "linkedin"}
used = set()


def find(day, desc, ch):
    key = next((v for k, v in KEYS.items() if desc.startswith(k)), None)
    if key is None:
        return None
    hits = []
    for m in MET:
        if m["svc"] != SVC.get(ch) or not m["due"].startswith(f"2026-11-{day:02d}") or m["id"] in used:
            continue
        t = m["text"]
        if key.endswith("@"):
            ok = m["due"][11:16] == key[:-1] and not t
        elif len(key) == 5 and key[2] == ":":
            ok = m["due"][11:16] == key
        else:
            ok = key.lower() in " ".join(t.split()).lower()
        if ok:
            hits.append(m)
    if len(hits) > 1:
        print("MULTIPLE", day, desc, ch, len(hits))
    if hits:
        used.add(hits[0]["id"])
        return hits[0]["m"]
    return None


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


def D(day):
    return dt.datetime(2026, 11, day)


def post(day, desc, ctype, unit, aud, chans=ALL, note=None):
    for c in chans:
        imp, eng, clk, mnote = metrics(find(day, desc, c))
        full = "; ".join(x for x in (note, mnote) if x) or None
        rows.append([D(day), desc, c, ctype, unit, "Organic", aud, full, imp, eng, clk])


def task(day, desc, unit="Other", note=None):
    rows.append([D(day), desc, "Other", "Other", unit, None, None, note, None, None, None])


DIRECT_FB = "Posted directly on Facebook, no caption in Buffer. Check what this was"
DIRECT_LI = "Posted directly on LinkedIn, text only"

# ---- Saturday 14 Nov (6 Days to go and the SMS are already in the tracker) ----
post(14, "Certification - HR Decoder info session: It's today, 4PM (register free)", "Flyer", "Main Certification", "HR professionals")
for i in range(1, 5):
    post(14, f"Facebook photo set (12:19pm), {i} of 4", "Picture", "Other", "General public", ("Facebook",), DIRECT_FB)
post(14, "Certification - HR Decoder: Certified to Lead (video)", "Video", "Main Certification", "HR professionals", ("Facebook",), "Posted directly on Facebook")

# ---- Sunday 15 Nov ----
post(15, "Happy birthday - Esther", "Flyer", "Admin", "General public")
post(15, "HR Summit - This Friday, 5 Days to Go", "Countdown post", "Other", "HR professionals")

# ---- Monday 16 Nov ----
post(16, "Cohort 49 - 3 Weeks to Go", "Countdown post", "Main Certification", "HR professionals")
post(16, "HR Summit - Big ideas deserve great minds (speakers, 4 days to go)", "Flyer", "Other", "HR professionals")
post(16, "HR Summit - Attendee Spotlight: Florentina (video)", "Video", "Other", "HR professionals")
post(16, "Facebook photo (2:01pm)", "Picture", "Other", "General public", ("Facebook",), DIRECT_FB)
task(16, "Design Summit brochure", note="Summit")

# ---- Tuesday 17 Nov ----
post(17, "HR Summit - It's This Friday (video)", "Video", "Other", "HR professionals")
post(17, "Facebook photo (12:21pm)", "Picture", "Other", "General public", ("Facebook",), DIRECT_FB)
task(17, "Design Summit telescopic flags", note="Summit")
task(17, "Design Summit brochure", note="Summit")

# ---- Wednesday 18 Nov ----
task(18, "Design Summit backdrops", note="Summit")
task(18, "Design HRCI exhibition booth", note="Summit")

# ---- Thursday 19 Nov ----
post(19, "Certification - Do you recognise anyone? Memory lane (8 photos)", "Carousel", "Main Certification", "Alumni")
post(19, "HR Summit - Tomorrow, we make it happen", "Flyer", "Other", "HR professionals")
task(19, "Design Summit screen animations", note="Summit")
task(19, "Design Summit walkway experience", note="Summit")

# ---- Friday 20 Nov (Summit day) ----
post(20, "Graduation & Induction Ceremony", "Picture", "Main Certification", "Alumni", ("Instagram",), "Posted directly on Instagram")
post(20, "HR Summit live - The atmosphere is set (opening)", "Carousel", "Other", "HR professionals")
post(20, "HR Summit live - Welcome address: Pearl P. Tehoda", "Carousel", "Other", "HR professionals")
post(20, "HR Summit live - Keynote: Kojo Addae-Mensah (Databank)", "Carousel", "Other", "HR professionals")
post(20, "HR Summit live - Regional keynote: Jocelyne Uwamahoro (Rwanda)", "Picture", "Other", "HR professionals")
post(20, "HR Summit live - Panel 1: Building scalable systems for businesses in Africa", "Carousel", "Other", "HR professionals")
post(20, "HR Summit live - Panel 2: The future of HR in Africa", "Carousel", "Other", "HR professionals")
task(20, "Lead Summit production", note="Summit")

# ---- Saturday 21 Nov ----
post(21, "Congratulations - Dr. Amy Dufrane, SPHR, CAE", "Other", "Other", "HR professionals", ("LinkedIn",), DIRECT_LI)
post(21, "HR Summit - Thank you for making it happen", "Flyer", "Other", "HR professionals")
post(21, "Facebook video (4:50pm)", "Video", "Other", "General public", ("Facebook",), DIRECT_FB)
post(21, "Cohort 49 - Your next career milestone could be closer than you think", "Flyer", "Main Certification", "HR professionals")

# ---- Sunday 22 Nov ----
post(22, "Facebook photo album (13 photos, 6:05am)", "Picture", "Other", "General public", ("Facebook",), DIRECT_FB)
post(22, "Graduation - Clack It! Ceremony highlights (video)", "Video", "Main Certification", "Alumni")
post(22, "Facebook photo (6:40am)", "Picture", "Other", "General public", ("Facebook",), DIRECT_FB)
post(22, "Graduation - Congratulations ladies (video)", "Video", "Main Certification", "Alumni", ("Instagram",), "Posted directly on Instagram")
post(22, "Facebook video (6:57am)", "Video", "Other", "General public", ("Facebook",), DIRECT_FB)
post(22, "HR Summit - Congratulations GCB Bank (People-Focused CEO of the Year)", "Other", "Other", "HR professionals", ("LinkedIn",), DIRECT_LI)
post(22, "HR Summit - Congratulations Leroy Botchey (HR Future Leader Under 35)", "Other", "Other", "HR professionals", ("LinkedIn",), DIRECT_LI)
post(22, "Graduation - Graduating in class and style (video)", "Video", "Main Certification", "Alumni")
post(22, "Facebook photo (4:42pm)", "Picture", "Other", "General public", ("Facebook",), DIRECT_FB)

# ---- Monday 23 Nov ----
post(23, "Facebook video (8:59am)", "Video", "Other", "General public", ("Facebook",), DIRECT_FB)
post(23, "Graduation - A proud day for us at HRCC", "Picture", "Main Certification", "Alumni")
task(23, "Compile all Summit photos and videos", note="Summit")
task(23, "Compile all graduation photos and videos", unit="Main Certification")
task(23, "Populate LinkedIn leads to Engine Room", unit="Main Certification", note="Cohort 49 LinkedIn lead ad")

# ---- Tuesday 24 Nov ----
post(24, "HR Summit - Thank you to our sponsors and partners", "Other", "Other", "HR professionals", ("LinkedIn",), DIRECT_LI)
post(24, "HR Summit - Congratulations Hollard Ghana", "Other", "Other", "HR professionals", ("LinkedIn",), DIRECT_LI)
task(24, "Thank-you visit to Kojo Addae-Mensah (Databank)", note="Summit")

# ---- Wednesday 25 Nov ----
post(25, "HR Summit - Winner: HR Excellence in Insurance (Hollard)", "Carousel", "Other", "HR professionals")
rows.append([D(25), "HR Fix", "TikTok", "Video", "Other", "Organic", "HR professionals", "Check channel and format (TikTok LIVE as before?). Not in Buffer, add TikTok numbers by hand", None, None, None])

# ---- Thursday 26 Nov ----
post(26, "Certification - Candidate Spotlight: Sneha Singh (SPHRi)", "Carousel", "Main Certification", "HR professionals")
post(26, "HR Summit - Winner: HR Excellence in Agriculture (Olam Agri)", "Carousel", "Other", "HR professionals")
post(26, "Congratulations - Matilda Koramah Ohemeng-Nkansah, SPHRi", "Other", "Main Certification", "Alumni", ("LinkedIn",), DIRECT_LI)
post(26, "Congratulations - Crysbel Walters", "Other", "Main Certification", "Alumni", ("LinkedIn",), DIRECT_LI)
post(26, "HR Summit - Thank you Raphael Otutey Blaboe", "Other", "Other", "HR professionals", ("LinkedIn",), DIRECT_LI)
task(26, "Edit mentorship video", unit="Mentorship")
task(26, "Create a video report for HRCI", note="Summit")
task(26, "Create a Summit resource folder for HRCI", note="Summit")

# ---- Friday 27 Nov ----
post(27, "HR Summit - Double winner: Vivo Energy (2 awards)", "Carousel", "Other", "HR professionals", note="Prepared and scheduled on Thu 26 Nov, went out Fri 10am")
post(27, "HR Summit - Thank-you visit to Kojo Addae-Mensah (Databank)", "Carousel", "Other", "HR professionals")
post(27, "Congratulations - Dorcas Okantey", "Other", "Main Certification", "Alumni", ("LinkedIn",), DIRECT_LI)
post(27, "Congratulations - Emmanuella Sekyi", "Other", "Main Certification", "Alumni", ("LinkedIn",), DIRECT_LI)
post(27, "Congratulations - Charlotte Owusu Ansah, SPHRi", "Other", "Main Certification", "Alumni", ("LinkedIn",), DIRECT_LI)
post(27, "Congratulations - Hannah Tiwaa Boateng", "Other", "Main Certification", "Alumni", ("LinkedIn",), DIRECT_LI)
post(27, "ACHR - Welcome Gracey Lartey to the Association of Certified HRs", "Other", "ACHR", "Alumni", ("LinkedIn",), DIRECT_LI)
task(27, "Design feedback form - ACHR", unit="ACHR")

# ---- Saturday 28 Nov ----
post(28, "Cohort 49 - It starts next weekend!", "Flyer", "Main Certification", "HR professionals")
post(28, "Facebook photo album (8 photos, 9:21am)", "Picture", "Other", "General public", ("Facebook",), DIRECT_FB)
post(28, "Graduation - Congratulations Grace (staff graduate, PHRi candidate)", "Flyer", "Main Certification", "General public")
task(28, "Send Summit email to HRCI", note="Summit. One-off partner email, not a broadcast, so logged as Other")

# ---------- write ----------
wb = Workbook()
ws = wb.active
ws.title = "Activity log 14-28 Nov"
ws.sheet_view.showGridLines = False
F = lambda **k: Font(name="Arial", **k)
ws["A1"] = "DIGITAL MARKETER  -  SILAS  -  ACTIVITY LOG, 14 TO 28 NOVEMBER 2026"
ws["A1"].font = F(b=True, sz=12, color="FF1B2A4A")
ws["A2"] = ("Same columns as the tracker's activity log (row 63 onwards). Copy rows 5 down and paste into the next empty row "
            "of the Digital Marketer tab. Posts and analytics come from Buffer (updated 28 to 29 Nov); tasks come from your list. "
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
s2["A1"] = "Summary, 14 to 28 November 2026"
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

# metrics for the 14 Nov rows that are already in the tracker
s3 = wb.create_sheet("Fill in tracker rows")
s3.sheet_view.showGridLines = False
s3["A1"] = "Analytics for rows already in the tracker (14 Nov, '6 Days to go'). Type these into those rows."
s3["A1"].font = F(b=True, sz=10, color="FF1B2A4A")
for i, h in enumerate(["Date", "Activity", "Channel", "Impressions", "Engagements", "Clicks", "Note"], 1):
    c = s3.cell(3, i, h); c.font = F(b=True, sz=9, color="FFFFFFFF"); c.fill = PatternFill("solid", fgColor="FF1B2A4A")
rr = 4
for ch in ALL:
    m = next((x for x in MET if x["svc"] == SVC[ch] and x["due"].startswith("2026-11-14T10:11") and x["id"] not in used), None)
    if m:
        used.add(m["id"])
        imp, eng, clk, mn = metrics(m["m"])
        for i, v in enumerate([D(14), "Post 6 Days to go", ch, imp, eng, clk, mn], 1):
            c = s3.cell(rr, i, v); c.font = F(sz=9)
        s3.cell(rr, 1).number_format = "d/m/yyyy"
        rr += 1
for k, v in zip("ABCDEFG", [11, 20, 12, 12, 12, 8, 34]):
    s3.column_dimensions[k].width = v
unused = [m for m in MET if m["id"] not in used]
for m in unused:
    print("UNUSED", m["due"][:16], m["svc"], m["text"][:50].replace("\n", " "))
wb.save(OUT)
print(len(rows), "rows;", dict(cc), dict(uc), "tasks", tasks)
