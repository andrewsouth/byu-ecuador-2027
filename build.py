#!/usr/bin/env python3
"""Generate index.html for the BYU Ecuador 2027 program site.

Reads the working master schedule (BYU_Ecuador_Summer_2027_Schedule.xlsx in the
Ecuador Study Abroad folder) and writes a single self-contained page styled to
the AJS Style Guide. Re-run after editing the workbook, then commit and push.
"""
import html
from datetime import date, datetime
from pathlib import Path

import openpyxl

XLSX = Path.home() / "Claude" / "Ecuador Study Abroad" / "BYU_Ecuador_Summer_2027_Schedule.xlsx"
OUT = Path(__file__).parent / "index.html"
UPDATED = "August 27, 2026"

wb = openpyxl.load_workbook(XLSX, data_only=False)


def esc(v):
    if v is None:
        return ""
    return html.escape(str(v).replace("NatEx", "Nature Experience"))


# Partner band colors, taken from each organization's own branding
PARTNERS = {
    "byu": ("BYU", "#002E5D"),
    "usfq": ("USFQ", "#ED1C24"),
    "iy": ("Iyarina Field School", "#F06D0A"),
    "nx": ("Nature Experience", "#5B9C48"),
}


def partner_for(d, team):
    """Which partner runs this team's day (drives the color bands)."""
    m, day = d.month, d.day
    if m == 5:
        if day <= 16 or day == 20:
            return "byu"
        if day <= 19:
            return "usfq"
        return "iy"
    if team == "ling":
        return "iy" if day <= 14 else "usfq"
    if day == 1:
        return "iy"
    if team == "eng":
        return "nx" if day <= 8 else "usfq"
    return "nx" if day <= 6 else "usfq"  # bio


# ---------------------------------------------------------------- itinerary
mi = wb["Master Itinerary"]
days = []
for r in range(6, mi.max_row + 1):
    d = mi.cell(row=r, column=2).value
    if not isinstance(d, (datetime, date)):
        continue
    days.append({
        "date": d.date() if isinstance(d, datetime) else d,
        "phase": mi.cell(row=r, column=4).value or "",
        "eng": mi.cell(row=r, column=6).value or "",
        "ling": mi.cell(row=r, column=8).value or "",
        "bio": mi.cell(row=r, column=10).value or "",
        "lead": mi.cell(row=r, column=11).value or "",
        "notes": mi.cell(row=r, column=14).value or "",
    })

itin_rows = []
last_phase = None
for d in days:
    if d["phase"] != last_phase:
        itin_rows.append(
            f'<tr class="phase"><td colspan="5">{esc(d["phase"])}</td></tr>')
        last_phase = d["phase"]
    sunday = d["date"].weekday() == 6
    cls = ' class="sun"' if sunday else ""
    datecell = d["date"].strftime("%a, %b %-d")
    note = esc(d["notes"])
    pe, pl, pb = (partner_for(d["date"], t) for t in ("eng", "ling", "bio"))
    if d["eng"] == d["ling"] == d["bio"] and pe == pl == pb:
        teams = (f'<td colspan="3" class="act b-{pe}">'
                 f'All teams: {esc(d["eng"])}</td>')
    else:
        teams = (f'<td class="act b-{pe}">{esc(d["eng"])}</td>'
                 f'<td class="act b-{pl}">{esc(d["ling"])}</td>'
                 f'<td class="act b-{pb}">{esc(d["bio"])}</td>')
    itin_rows.append(
        f'<tr{cls}><td class="date">{datecell}</td>{teams}'
        f'<td class="note">{note}</td></tr>')
itinerary_table = "\n".join(itin_rows)

# ---------------------------------------------------------------- decisions
oq = wb["Open Questions"]
MARKERS = ["DECIDED 27 Aug 2026:", "ASKED IN RFP 27 Aug 2026:",
           "ASKED IN RFPS 27 Aug 2026:"]
dec_rows = []
for r in range(5, oq.max_row + 1):
    topic = oq.cell(row=r, column=2).value
    if not topic:
        continue
    text = str(oq.cell(row=r, column=3).value or "")
    status = str(oq.cell(row=r, column=7).value or "")
    detail = text
    for m in MARKERS:
        if m in text:
            detail = text.split(m, 1)[1].strip()
            break
    if detail:
        detail = detail[0].upper() + detail[1:]
    pill = ("decided" if status == "Decided" else "waiting")
    dec_rows.append(
        f'<tr><td class="topic">{esc(topic)}</td><td>{esc(detail)}</td>'
        f'<td><span class="pill {pill}">{esc(status)}</span></td></tr>')
decisions_table = "\n".join(dec_rows)

# ---------------------------------------------------------------- partner scope
ps = wb["Partner Scope"]
scope = {}
for r in range(5, ps.max_row + 1):
    partner = ps.cell(row=r, column=1).value
    if partner not in ("BYU", "USFQ", "Iyarina", "NatEx"):
        continue
    scope.setdefault(partner, []).append(
        [ps.cell(row=r, column=c).value for c in range(2, 7)])

PARTNER_TITLES = {
    "USFQ": "USFQ (Universidad San Francisco de Quito)",
    "Iyarina": "Iyarina Field School",
    "NatEx": "Nature Experience (Nature Experience Cia. Ltda.)",
    "BYU": "What BYU keeps",
}
scope_html = []
for p in ("USFQ", "Iyarina", "NatEx", "BYU"):
    rows = "".join(
        f'<tr><td class="topic">{esc(l)}</td><td>{esc(dt)}</td><td>{esc(g)}</td>'
        f'<td>{esc(hc)}</td><td>{esc(sv)}</td></tr>'
        for l, dt, g, hc, sv in scope.get(p, []))
    note = ("" if p == "BYU" else
            '<p class="caption">RFP drafted August 27, 2026 (not yet sent).</p>')
    scope_html.append(
        f'<h3>{esc(PARTNER_TITLES[p])}</h3>{note}'
        f'<div class="tw"><table><thead><tr><th>Leg</th><th>Dates</th>'
        f'<th>Group</th><th>People</th><th>Services requested</th></tr></thead>'
        f'<tbody>{rows}</tbody></table></div>')
partners_html = "\n".join(scope_html)

# ---------------------------------------------------------------- calendar
# chips: (partner class, label, pending) — pending renders dashed
CAL = {
    (5, 14): [("byu", "Arrivals begin", 0)],
    (5, 15): [("byu", "Arrivals", 0)],
    (5, 16): [("byu", "Church, Quito", 0)],
    (5, 17): [("usfq", "Quito orientation", 0)],
    (5, 18): [("usfq", "Quito orientation", 0)],
    (5, 19): [("usfq", "Quito orientation", 0)],
    (5, 20): [("byu", "Travel to Iyarina", 0)],
    (5, 21): [("iy", "Iyarina orientation", 0)],
    (5, 22): [("iy", "Canoe to Geyapare", 0)],
    (5, 23): [("iy", "Geyapare", 0)], (5, 24): [("iy", "Geyapare", 0)],
    (5, 25): [("iy", "Geyapare", 0)], (5, 26): [("iy", "Geyapare", 0)],
    (5, 27): [("iy", "Geyapare", 0)], (5, 28): [("iy", "Geyapare", 0)],
    (5, 29): [("iy", "Geyapare", 0)],
    (5, 30): [("iy", "Return to Iyarina", 0)],
    (5, 31): [("iy", "Iyarina", 0)],
    (6, 1): [("iy", "Iyarina", 0)],
    (6, 2): [("nx", "E+B to Papallacta", 0), ("iy", "L Iyarina", 0)],
    (6, 3): [("nx", "E+B Papallacta", 0), ("iy", "L Iyarina", 0)],
    (6, 4): [("nx", "E+B Papallacta", 0), ("iy", "L Iyarina", 0)],
    (6, 5): [("nx", "B to Choco", 0), ("nx", "E to Antisana", 0), ("iy", "L Iyarina", 0)],
    (6, 6): [("nx", "B Choco", 0), ("nx", "E Antisana", 0), ("iy", "L Iyarina", 0)],
    (6, 7): [("usfq", "B Tandayapa hand-off", 0), ("nx", "E Antisana", 0), ("iy", "L Iyarina", 0)],
    (6, 8): [("usfq", "B Tandayapa", 0), ("nx", "E hand-off, evening", 0), ("iy", "L Iyarina", 0)],
    (6, 9): [("usfq", "E+B Tandayapa", 0), ("iy", "L Iyarina", 0)],
    (6, 10): [("usfq", "E+B Tandayapa", 0), ("iy", "L Iyarina", 0)],
    (6, 11): [("usfq", "E+B Tandayapa", 0), ("iy", "L Iyarina", 0)],
    (6, 12): [("usfq", "E+B to Otavalo", 0), ("iy", "L Iyarina", 0)],
    (6, 13): [("usfq", "E+B Otavalo", 0), ("iy", "L Iyarina", 0)],
    (6, 14): [("usfq", "All to Quito", 0), ("iy", "L to Quito", 0)],
    (6, 15): [("usfq", "21 to Galápagos", 1), ("byu", "18 fly home", 0)],
    (6, 16): [("usfq", "Galápagos", 1)], (6, 17): [("usfq", "Galápagos", 1)],
    (6, 18): [("usfq", "Galápagos", 1)], (6, 19): [("usfq", "Galápagos", 1)],
    (6, 20): [("usfq", "Galápagos", 1)], (6, 21): [("usfq", "Galápagos", 1)],
    (6, 22): [("usfq", "Galápagos, fly home", 1)],
}


def month_grid(name, mn, first_dow, ndays):
    cells = ['<div class="cal">']
    for wd in ("Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"):
        cells.append(f'<div class="dh">{wd}</div>')
    cells.extend("<div></div>" for _ in range(first_dow))
    for d in range(1, ndays + 1):
        chips = CAL.get((mn, d), [])
        off = "" if chips else " off"
        body = "".join(
            f'<div class="chip {c}{" pend" if q else ""}">{html.escape(t)}</div>'
            for c, t, q in chips)
        cells.append(f'<div class="dc{off}"><div class="dn">{d}</div>{body}</div>')
    cells.append("</div>")
    return f"<h3>{name}</h3>" + "".join(cells)


calendar_html = month_grid("May 2027", 5, 6, 31) + month_grid("June 2027", 6, 2, 30)

# ---------------------------------------------------------------- page
page = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="robots" content="noindex">
<title>BYU Ecuador 2027</title>
<style>
:root {{ --navy:#002E5D; --ink:#1F1F1F; --gray:#4A4A4A; --hair:#D5D7D9; --blue:#0047BA; --slate:#7C878E; }}
* {{ box-sizing:border-box; }}
body {{ margin:0; background:#FFFFFF; color:var(--ink); font:16px/1.6 Arial, Helvetica, sans-serif; }}
.wrap {{ max-width:1000px; margin:0 auto; padding:0 20px 64px; }}
nav {{ position:sticky; top:0; background:#FFFFFF; border-bottom:1px solid var(--hair); z-index:5; }}
nav .wrap {{ padding:10px 20px; display:flex; flex-wrap:wrap; gap:4px 18px; align-items:baseline; }}
nav b {{ font-family:Georgia, serif; color:var(--navy); margin-right:8px; }}
nav a {{ color:var(--navy); text-decoration:none; font-size:14px; }}
nav a:hover {{ text-decoration:underline; }}
h1 {{ font:bold 32px Georgia, serif; color:var(--navy); margin:40px 0 6px; }}
h2 {{ font:bold 24px Georgia, serif; color:var(--navy); margin:48px 0 10px; }}
h3 {{ font:bold 19px Georgia, serif; color:var(--navy); margin:28px 0 8px; }}
.subtitle {{ color:var(--gray); font-size:18px; margin:0 0 4px; }}
.caption {{ color:var(--gray); font-size:13.5px; font-style:italic; margin:6px 0 12px; }}
.tw {{ overflow-x:auto; }}
table {{ border-collapse:collapse; width:100%; font-size:14.5px; }}
th, td {{ border:1px solid var(--hair); padding:7px 10px; text-align:left; vertical-align:top; }}
th {{ color:var(--navy); background:#FFFFFF; }}
td.topic {{ font-weight:bold; white-space:nowrap; }}
td.date {{ white-space:nowrap; font-weight:bold; }}
td.note {{ color:var(--gray); font-size:13px; }}
td.all {{ }}
tr.phase td {{ font-family:Georgia, serif; font-weight:bold; color:var(--navy); background:#F4F6F8; border-left:1px solid var(--hair); }}
tr.sun td {{ background:#FBFBFC; }}
.pill {{ font-size:12.5px; font-weight:bold; white-space:nowrap; }}
.pill.decided {{ color:#1E5B31; }}
.pill.waiting {{ color:var(--slate); }}
ol li, ul li {{ margin:6px 0; }}
.cal {{ display:grid; grid-template-columns:repeat(7, 1fr); gap:4px; margin:8px 0 24px; }}
.dh {{ font-size:12px; color:var(--gray); text-align:center; padding:2px 0; }}
.dc {{ border:1px solid var(--hair); border-radius:4px; min-height:74px; padding:4px 5px; }}
.dc.off {{ background:#FAFAFB; }}
.dn {{ font-size:12px; color:var(--gray); }}
.chip {{ font-size:11.5px; line-height:1.35; padding:1px 5px 1px 7px; border-radius:0 4px 4px 0; margin-top:3px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }}
.chip.usfq {{ background:#FBE5E6; color:#8E1014; border-left:3px solid #ED1C24; }}
.chip.iy {{ background:#FCE9DA; color:#8F3F04; border-left:3px solid #F06D0A; }}
.chip.nx {{ background:#EAF3E3; color:#3C6B2F; border-left:3px solid #5B9C48; }}
.chip.byu {{ background:#E3E9F0; color:#002E5D; border-left:3px solid #002E5D; }}
.chip.pend {{ outline:2px dashed #9AA4AD; outline-offset:-2px; }}
td.act {{ border-bottom:6px solid var(--hair); }}
td.b-byu {{ border-bottom-color:#002E5D; }}
td.b-usfq {{ border-bottom-color:#ED1C24; }}
td.b-iy {{ border-bottom-color:#F06D0A; }}
td.b-nx {{ border-bottom-color:#5B9C48; }}
.sw {{ display:inline-block; width:26px; height:8px; border-radius:2px; vertical-align:middle; margin-right:5px; }}
.legend {{ display:flex; flex-wrap:wrap; gap:10px; margin:10px 0 4px; font-size:13px; color:var(--gray); }}
.legend .chip {{ margin:0; }}
@media (max-width:720px) {{ .cal {{ font-size:10px; }} .chip {{ font-size:10px; }} }}
</style>
</head>
<body>
<nav><div class="wrap"><b>BYU Ecuador 2027</b>
<a href="#overview">Overview</a> <a href="#calendar">Calendar</a>
<a href="#itinerary">Day by day</a> <a href="map.html">Program map</a> <a href="#partners">Partners</a>
<a href="#decisions">Decisions</a> <a href="#next">Next steps</a>
</div></nav>
<div class="wrap">

<h1 id="overview">BYU Ecuador 2027</h1>
<p class="subtitle">Interdisciplinary sustainable development study abroad, May 14 to June 22, 2027</p>
<p class="caption">Working plan for co-director review. Updated {UPDATED}. Please send corrections and confirmations to Andrew South.</p>

<p>Thirty-nine participants travel in three teams (Engineering, Linguistics, and Biology) that move
together for the first half of the program, split into separate tracks for twelve days, and rejoin in
Quito on June 14. An opt-in group of 21 continues to the Galápagos before flying home.</p>

<h3>Academic aims</h3>
<ol>
<li>Engagement with the history and culture of Ecuador, from pre-Columbian through post-colonial to the modern era.</li>
<li>The full range of biomes within a small national footprint: upper Amazon basin, cloud forest, highlands, glacial mountains, coastal regions, and tropical islands.</li>
<li>The water cycle, observed across those biomes, topographies, and geographies.</li>
<li>Extreme biodiversity, again within a small national footprint.</li>
</ol>

<h3>Who is traveling</h3>
<div class="tw"><table>
<thead><tr><th>Team</th><th>Students</th><th>Non-students</th><th>Total</th></tr></thead>
<tbody>
<tr><td class="topic">Engineering</td><td>10</td><td>2</td><td>12</td></tr>
<tr><td class="topic">Linguistics</td><td>8</td><td>3</td><td>11</td></tr>
<tr><td class="topic">Biology</td><td>12</td><td>4</td><td>16</td></tr>
<tr><td class="topic">All teams</td><td>30</td><td>9</td><td>39</td></tr>
</tbody></table></div>
<p class="caption">Headcounts are best estimates. Final numbers will be confirmed once the program is locked.</p>

<h2 id="calendar">Calendar at a glance</h2>
<p>Each day is colored by the partner responsible. E, B, and L mark the Engineering, Biology, and
Linguistics teams when they are apart. Dashed outlines are Galápagos dates still to be proposed by USFQ.</p>
<div class="legend">
<span class="chip usfq">USFQ</span>
<span class="chip iy">Iyarina Field School</span>
<span class="chip nx">Nature Experience</span>
<span class="chip byu">BYU</span>
<span class="chip pend" style="color:#4A4A4A">dates pending proposal</span>
</div>
{calendar_html}

<h2 id="itinerary">Day by day</h2>
<p>Drawn from the working master schedule. The colored band under each activity shows the partner
responsible for that team that day. Sundays keep mornings free for a BYU-led worship service,
with light cultural or reflective activities in the afternoon.</p>
<div class="legend">
<span><span class="sw" style="background:#ED1C24"></span>USFQ</span>
<span><span class="sw" style="background:#F06D0A"></span>Iyarina Field School</span>
<span><span class="sw" style="background:#5B9C48"></span>Nature Experience</span>
<span><span class="sw" style="background:#002E5D"></span>BYU</span>
</div>
<div class="tw"><table>
<thead><tr><th>Date</th><th>Engineering</th><th>Linguistics</th><th>Biology</th><th>Notes</th></tr></thead>
<tbody>
{itinerary_table}
</tbody></table></div>

<h2 id="partners">Partners and scope</h2>
<p>Three requests for proposal were drafted on August 27, 2026, one per partner. Each asks the partner
to propose program content against the academic aims (not just quote a price), to price in whatever
structure suits them, and to itemize what the price excludes so an all-in student cost can be built.</p>
{partners_html}

<h2 id="decisions">Decisions and open items</h2>
<p>Every planning question now has a disposition: decided by BYU, or delegated to a partner inside its
RFP and awaiting the proposal.</p>
<div class="tw"><table>
<thead><tr><th>Topic</th><th>Decision or ask</th><th>Status</th></tr></thead>
<tbody>
{decisions_table}
</tbody></table></div>

<h2 id="next">Process and next steps</h2>
<ol>
<li><b>Done:</b> working master schedule, partner scopes, and the three RFPs (drafted August 27, 2026).</li>
<li><b>Now:</b> co-directors review this plan and confirm the decisions above, especially dates, hand-offs, the Sunday policy, and the Galápagos opt-in approach.</li>
<li>Send each RFP with a cover message carrying contact details and response timing.</li>
<li>Receive proposals; resolve the four items marked awaiting proposal (Galápagos dates, the Linguistics program, water-cycle sites and equipment, and cost exclusions).</li>
<li>Contract with partners and build the all-in student cost from the itemized exclusions.</li>
<li>Open program registration, with the Galápagos opt-in (first-come with deposit) committed at sign-up.</li>
</ol>

<p class="caption">Prepared by Andrew South, Civil and Construction Engineering, Brigham Young University.
Generated from the working master schedule; this page is informational and not an offer or itinerary commitment.</p>
</div>
</body>
</html>
"""
OUT.write_text(page, encoding="utf-8")
print(f"wrote {OUT} ({len(page):,} bytes)")
