#!/usr/bin/env python3
"""Generate index.html for the BYU Ecuador 2027 program site.

Reads the working master schedule (BYU_Ecuador_Summer_2027_Schedule.xlsx in the
Ecuador Study Abroad folder) and writes a single self-contained page styled to
the AJS Style Guide. Re-run after editing the workbook, then commit and push.
"""
import html
import re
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
        if day == 17:
            return "usfq"  # campus day
        if day <= 20:
            return "byu"
        return "iy"
    if team == "ling":
        return "iy" if day <= 14 else "usfq"
    if day == 1:
        return "iy"
    if day >= 15:
        return "usfq"  # Galapagos
    if day >= 12:
        return "byu"  # Otavalo and the Quito overnight, BYU-run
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


MONTHS = {"May": 5, "Jun": 6}

def leg_days(dates):
    """Inclusive day count from Partner Scope date strings like '17-19 May',
    '20 May - 2 Jun', '14 Jun'. Returns '' when it isn't a simple range."""
    s = str(dates)
    pairs = re.findall(r"(\d{1,2})(?:-(\d{1,2}))?\s*(May|Jun)", s)
    if not pairs or "and return" in s:
        return ""
    from datetime import date as _d
    a, b, m = pairs[0]
    start = _d(2027, MONTHS[m], int(a))
    if len(pairs) > 1:
        a2, b2, m2 = pairs[-1]
        end = _d(2027, MONTHS[m2], int(b2 or a2))
    else:
        end = _d(2027, MONTHS[m], int(b or a))
    return str((end - start).days + 1)

PARTNER_TITLES = {
    "USFQ": ("USFQ (Universidad San Francisco de Quito)", "#ED1C24"),
    "Iyarina": ("Iyarina Field School", "#F06D0A"),
    "NatEx": ("Nature Experience (Nature Experience Cia. Ltda.)", "#5B9C48"),
    "BYU": ("What BYU runs directly", "#002E5D"),
}
scope_html = []
for p in ("USFQ", "Iyarina", "NatEx", "BYU"):
    title, color = PARTNER_TITLES[p]
    rows = "".join(
        f'<tr><td class="topic">{esc(l)}</td><td class="when">{esc(dt)}</td>'
        f'<td class="num">{leg_days(dt)}</td>'
        f'<td class="when">{esc(g)}</td><td class="num">{esc(hc)}</td>'
        f'<td>{esc(sv)}</td></tr>'
        for l, dt, g, hc, sv in scope.get(p, []))
    note = ("" if p == "BYU" else
            '<p class="caption">RFP drafted August 27, 2026 (not yet sent).</p>')
    scope_html.append(
        f'<h3><span class="key" style="background:{color}"></span>{esc(title)}</h3>{note}'
        f'<div class="tw"><table><thead><tr><th>Leg</th><th>Dates</th>'
        f'<th class="num">Days</th><th>Group</th><th class="num">People</th><th>Services requested</th></tr></thead>'
        f'<tbody>{rows}</tbody></table></div>')
partners_html = "\n".join(scope_html)

# ---------------------------------------------------------------- calendar
# chips: (partner class, label, pending) — pending renders dashed
CAL = {
    (5, 15): [("byu", "Arrive Quito, evening", 0)],
    (5, 16): [("byu", "Church, Quito", 0)],
    (5, 17): [("usfq", "USFQ campus day", 0)],
    (5, 18): [("byu", "Quito program", 0)],
    (5, 19): [("byu", "Quito program", 0)],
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
    (6, 12): [("byu", "E+B to Otavalo", 0), ("iy", "L Iyarina", 0)],
    (6, 13): [("byu", "E+B Otavalo", 0), ("iy", "L Iyarina", 0)],
    (6, 14): [("byu", "All to Quito", 0), ("iy", "L to Quito", 0)],
    (6, 15): [("usfq", "21 to Galápagos", 1), ("byu", "18 fly home", 0)],
    (6, 16): [("usfq", "Galápagos", 1)], (6, 17): [("usfq", "Galápagos", 1)],
    (6, 18): [("usfq", "Galápagos", 1)], (6, 19): [("usfq", "Galápagos", 1)],
    (6, 20): [("usfq", "Galápagos", 1)],
    (6, 21): [("usfq", "Galápagos, fly home", 1)],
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
            f'<div class="chip {c}{" pend" if q else ""}" title="{html.escape(t)}">{html.escape(t)}</div>'
            for c, t, q in chips)
        cells.append(f'<div class="dc{off}"><div class="dn">{d}</div>{body}</div>')
    cells.append("</div>")
    return f"<h3>{name}</h3>" + "".join(cells)


calendar_html = month_grid("May 2027", 5, 6, 31) + month_grid("June 2027", 6, 2, 30)

# ---------------------------------------------------------------- page
CSS = """
:root { --paper:#FBFAF7; --ink:#1C232B; --muted:#5B6470; --line:#E4E2DB; --line-strong:#C9C7BF;
        --accent:#002E5D; --link:#0A4B8C; --card:#FFFFFF;
        --usfq:#D91A22; --iy:#E0640A; --nx:#4E8C3D; --byu:#002E5D;
        --usfq-bg:#FBE7E7; --usfq-tx:#8E1014; --iy-bg:#FBEADB; --iy-tx:#8F3F04;
        --nx-bg:#E9F2E2; --nx-tx:#33602A; --byu-bg:#E4EAF1; --byu-tx:#002E5D;
        --ok:#1E7A3C; --wait:#77808B; }
@media (prefers-color-scheme:dark) { :root {
        --paper:#14181D; --ink:#E9E7E2; --muted:#9AA3AD; --line:#2B3138; --line-strong:#454C55;
        --accent:#9FC0E8; --link:#8FB9EA; --card:#1B2129;
        --usfq:#E85B60; --iy:#F08A3E; --nx:#7BB565; --byu:#7FA5D6;
        --usfq-bg:#3A1517; --usfq-tx:#F4A9AC; --iy-bg:#3A2310; --iy-tx:#F5B983;
        --nx-bg:#1E3018; --nx-tx:#AFD69C; --byu-bg:#16283E; --byu-tx:#AECBEC;
        --ok:#6FCF8F; --wait:#8B95A1; } }
* { box-sizing:border-box; }
html { scroll-behavior:smooth; }
@media (prefers-reduced-motion:reduce) { html { scroll-behavior:auto; } }
body { margin:0; background:var(--paper); color:var(--ink);
       font:15px/1.65 Archivo, Arial, Helvetica, sans-serif; -webkit-font-smoothing:antialiased; }
.wrap { max-width:1080px; margin:0 auto; padding:0 28px; }
a { color:var(--link); }
:focus-visible { outline:2px solid var(--accent); outline-offset:2px; }
.skip { position:absolute; left:-9999px; top:0; background:var(--accent); color:var(--paper);
        padding:8px 14px; border-radius:0 0 6px 0; z-index:99; text-decoration:none; }
.skip:focus { left:0; }
nav { position:sticky; top:0; background:color-mix(in srgb, var(--paper) 86%, transparent);
      backdrop-filter:blur(10px); -webkit-backdrop-filter:blur(10px);
      border-bottom:1px solid var(--line); z-index:10; }
nav .wrap { display:flex; flex-wrap:wrap; gap:4px 22px; align-items:baseline; padding-top:13px; padding-bottom:13px; }
.brand { font-family:Fraunces, Georgia, serif; font-weight:700; font-size:15px;
         color:var(--ink); text-decoration:none; margin-right:12px; }
nav a.nl { font-size:13px; color:var(--muted); text-decoration:none; padding:2px 0;
           border-bottom:2px solid transparent; }
nav a.nl:hover { color:var(--ink); }
nav a.nl.on { color:var(--ink); border-bottom-color:var(--accent); }
header.hero { padding:76px 0 8px; scroll-margin-top:64px; }
header.hero.small { padding:56px 0 0; }
header.hero.small h1 { font-size:clamp(30px, 4.5vw, 44px); }
.eyebrow { font:500 12px/1.5 'IBM Plex Mono', ui-monospace, monospace; letter-spacing:0.14em;
           text-transform:uppercase; color:var(--muted); margin:0 0 12px; }
h1 { font-family:Fraunces, Georgia, serif; font-weight:700;
     font-size:clamp(40px, 6.5vw, 62px); line-height:1.04; letter-spacing:-0.015em;
     margin:0 0 22px; text-wrap:balance; }
.lede { font-size:clamp(16px, 2.2vw, 18.5px); line-height:1.6; color:var(--muted);
        max-width:64ch; margin:0 0 10px; }
.lede strong { color:var(--ink); font-weight:600; }
.stats { display:grid; grid-template-columns:repeat(auto-fit, minmax(130px, 1fr));
         border-top:1px solid var(--line-strong); border-bottom:1px solid var(--line-strong);
         margin:40px 0 0; }
.stat { padding:18px 16px 16px 0; }
.stat .n { font-family:Fraunces, Georgia, serif; font-weight:600; font-size:34px;
           line-height:1.1; font-variant-numeric:tabular-nums; }
.stat .l { font:500 10.5px/1.5 'IBM Plex Mono', ui-monospace, monospace;
           text-transform:uppercase; letter-spacing:0.12em; color:var(--muted); margin-top:5px; }
section { padding-top:76px; scroll-margin-top:64px; }
h2 { font-family:Fraunces, Georgia, serif; font-weight:700;
     font-size:clamp(26px, 3.4vw, 33px); line-height:1.12; letter-spacing:-0.01em;
     margin:0 0 12px; text-wrap:balance; }
.sub { color:var(--muted); font-size:15px; max-width:72ch; margin:0 0 22px; }
h3 { font-family:Fraunces, Georgia, serif; font-weight:600; font-size:19px; margin:36px 0 10px; }
.key { display:inline-block; width:12px; height:12px; border-radius:3px; margin-right:9px; }
.caption { color:var(--muted); font-size:12.5px; font-style:italic; margin:8px 0 0; }
.tw { overflow-x:auto; }
table { border-collapse:collapse; width:100%; font-size:13.5px; margin-top:8px; }
th { font:500 10.5px/1.5 'IBM Plex Mono', ui-monospace, monospace; letter-spacing:0.11em;
     text-transform:uppercase; color:var(--muted); text-align:left;
     padding:0 16px 9px 0; border-bottom:1px solid var(--line-strong); vertical-align:bottom; }
td { padding:10px 16px 10px 0; border-bottom:1px solid var(--line); text-align:left; vertical-align:top; }
th.num, td.num { text-align:left; font-variant-numeric:tabular-nums; white-space:nowrap; }
td.topic { font-weight:600; white-space:nowrap; }
td.when { white-space:nowrap; color:var(--muted);
          font:12.5px 'IBM Plex Mono', ui-monospace, monospace; }
td.date { white-space:nowrap; font:12.5px 'IBM Plex Mono', ui-monospace, monospace; }
td.note { color:var(--muted); font-size:12.5px; }
table.teams { max-width:560px; }
tr.phase td { font:500 11px/1.5 'IBM Plex Mono', ui-monospace, monospace; letter-spacing:0.14em;
              text-transform:uppercase; color:var(--accent);
              border-bottom:2px solid var(--accent); padding:36px 0 6px; }
tr.sun td.date { color:var(--accent); font-weight:700; }
td.act { border-bottom:5px solid var(--line); }
td.b-byu { border-bottom-color:var(--byu); }
td.b-usfq { border-bottom-color:var(--usfq); }
td.b-iy { border-bottom-color:var(--iy); }
td.b-nx { border-bottom-color:var(--nx); }
.pill { font-size:12px; font-weight:600; white-space:nowrap; }
.pill::before { content:""; display:inline-block; width:7px; height:7px; border-radius:50%;
                background:currentColor; margin-right:6px; vertical-align:1px; }
.pill.decided { color:var(--ok); }
.pill.waiting { color:var(--wait); }
ol.fancy { list-style:none; margin:16px 0 0; padding:0; counter-reset:item; }
ol.fancy li { counter-increment:item; position:relative; padding-left:46px; margin:0 0 15px; max-width:72ch; }
ol.fancy li::before { content:counter(item); position:absolute; left:0; top:-4px;
                      font-family:Fraunces, Georgia, serif; font-weight:600; font-size:23px;
                      color:var(--accent); font-variant-numeric:tabular-nums; }
.cal { display:grid; grid-template-columns:repeat(7, minmax(0, 1fr)); gap:5px; margin:10px 0 30px; min-width:680px; }
.dh { font:500 10.5px/1.6 'IBM Plex Mono', ui-monospace, monospace; letter-spacing:0.08em;
      text-transform:uppercase; color:var(--muted); text-align:center; padding:2px 0; }
.cal .dh:first-child { color:var(--accent); font-weight:700; }
.dc { border:1px solid var(--line); border-radius:6px; min-height:80px; padding:5px 6px; background:var(--card); }
.dc.off { background:transparent; }
.dn { font:11.5px 'IBM Plex Mono', ui-monospace, monospace; color:var(--muted); }
.chip { font-size:11.5px; line-height:1.35; padding:2px 6px 2px 7px; border-radius:0 4px 4px 0;
        margin-top:3px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
.chip.usfq { background:var(--usfq-bg); color:var(--usfq-tx); border-left:3px solid var(--usfq); }
.chip.iy { background:var(--iy-bg); color:var(--iy-tx); border-left:3px solid var(--iy); }
.chip.nx { background:var(--nx-bg); color:var(--nx-tx); border-left:3px solid var(--nx); }
.chip.byu { background:var(--byu-bg); color:var(--byu-tx); border-left:3px solid var(--byu); }
.chip.pend { outline:2px dashed var(--line-strong); outline-offset:-2px; }
.legend { display:flex; flex-wrap:wrap; gap:10px 14px; margin:12px 0 6px; font-size:12.5px; color:var(--muted); align-items:center; }
.legend .chip { margin:0; display:inline-block; width:176px; text-align:center; box-sizing:border-box; }
.sw { display:inline-block; width:26px; height:8px; border-radius:2px; vertical-align:middle; margin-right:6px; }
.photos { display:grid; grid-template-columns:repeat(auto-fit, minmax(240px, 1fr)); gap:14px; margin-top:18px; }
.photos figure { margin:0; }
.photos img { width:100%; aspect-ratio:4/3; object-fit:cover; border-radius:8px; display:block; border:1px solid var(--line); }
.photos figcaption { font:500 11px/1.6 'IBM Plex Mono', ui-monospace, monospace; letter-spacing:0.08em;
                     text-transform:uppercase; color:var(--muted); margin-top:7px; }
.foot { margin-top:84px; border-top:1px solid var(--line); padding-top:20px; padding-bottom:56px; }
.reveal { opacity:0; transform:translateY(14px); transition:opacity .55s ease, transform .55s ease; }
.reveal.in { opacity:1; transform:none; }
@media (prefers-reduced-motion:reduce) { .reveal { opacity:1; transform:none; transition:none; } }
@media (max-width:720px) { .stat .n { font-size:27px; } section { padding-top:56px; } }
"""

SCRIPT = """
<script>
(function () {
  if (matchMedia('(prefers-reduced-motion: reduce)').matches) return;
  if (!('IntersectionObserver' in window)) return;
  var blocks = [].slice.call(document.querySelectorAll('main section, header.hero'));
  var ro = new IntersectionObserver(function (es) {
    es.forEach(function (e) { if (e.isIntersecting) { e.target.classList.add('in'); ro.unobserve(e.target); } });
  }, { rootMargin: '0px 0px -8% 0px' });
  blocks.forEach(function (s) { s.classList.add('reveal'); ro.observe(s); });
})();
</script>
"""

FOOT = """<p class="caption foot">Prepared by Andrew South, Civil and Construction Engineering, Brigham Young University.
Generated from the working master schedule; this page is informational and not an offer or itinerary commitment.</p>"""


def shell(title, active, body):
    links = [("Program map", "map.html")]
    nav = " ".join(
        f'<a class="nl{" on" if name == active else ""}" href="{href}">{name}</a>'
        for name, href in links)
    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="robots" content="noindex">
<meta name="color-scheme" content="light dark">
<title>{title}</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,600;9..144,700&family=Archivo:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;500&display=swap" rel="stylesheet">
<style>{CSS}</style>
</head>
<body>
<a class="skip" href="#main">Skip to content</a>
<nav aria-label="Site"><div class="wrap"><a class="brand" href="index.html">Ecuador Sustainable Development &amp; Biodiversity</a>
{nav}
</div></nav>
<main id="main"><div class="wrap">
{body}
</div></main>
{SCRIPT}
</body>
</html>
"""


index_body = f"""
<header class="hero" id="overview">
<p class="eyebrow">May 15 to June 21, 2027 &middot; Quito &middot; Amazon &middot; Andes &middot; Gal&aacute;pagos</p>
<h1>Ecuador Sustainable Development &amp; Biodiversity</h1>
<p class="lede"><strong>Thirty-nine people, thirty-eight days, every biome Ecuador has.</strong>
This BYU interdisciplinary study abroad sends three teams (Engineering, Linguistics, and Biology)
through Ecuador together, splits them into separate tracks for twelve days, and regathers everyone
in Quito on June 14. An opt-in group of 21 continues to the Gal&aacute;pagos before flying home.</p>
<p class="caption">Working plan for co-director review. Updated {UPDATED}. Please send corrections and confirmations to Andrew South.</p>
<div class="stats">
<div class="stat"><div class="n">39</div><div class="l">Travelers</div></div>
<div class="stat"><div class="n">3</div><div class="l">Teams</div></div>
<div class="stat"><div class="n">38</div><div class="l">Days</div></div>
<div class="stat"><div class="n">10</div><div class="l">Sites</div></div>
<div class="stat"><div class="n">4</div><div class="l">Partners</div></div>
</div>
</header>

<section id="photos">
<p class="eyebrow">From the field</p>
<h2>The country the program is built around</h2>
<p class="sub">Scenes from earlier BYU fieldwork in Ecuador, spanning the ground the 2027 program
covers: Quito&rsquo;s historic center, the highland craters and glaciated volcanoes, the p&aacute;ramo
water systems the Engineering team will study, and the Amazon riverbank sites reached by canoe.</p>
<div class="photos">
<figure><img src="images/quito-plaza-san-francisco.jpg" loading="lazy" alt="Plaza San Francisco in Quito's historic center, with a tiled church dome under a cloudy sky"><figcaption>Quito, historic center</figcaption></figure>
<figure><img src="images/pululahua-crater.jpg" loading="lazy" alt="Farmland floor of the Pululahua volcanic crater ringed by green peaks"><figcaption>Pululahua crater, highlands</figcaption></figure>
<figure><img src="images/antisana-volcano.jpg" loading="lazy" alt="The glaciated summit of Antisana volcano wrapped in cloud above paramo hills"><figcaption>Antisana, 5,704 m</figcaption></figure>
<figure><img src="images/paramo-reservoir-antisana.jpg" loading="lazy" alt="A stone path through paramo tussock grass leading to a high reservoir under low cloud"><figcaption>P&aacute;ramo reservoir, Antisana</figcaption></figure>
<figure><img src="images/rio-antisana-gauge-station.jpg" loading="lazy" alt="A solar-powered stream gauge station beside the Rio Antisana in a mossy canyon"><figcaption>R&iacute;o Antisana gauge station</figcaption></figure>
<figure><img src="images/tepapare-camp-riverbank.jpg" loading="lazy" alt="Thatched-roof buildings of the Tepapare camp on a forested Amazon riverbank"><figcaption>Tepapare camp, Amazon</figcaption></figure>
</div>

<h3>The work, and the people doing it</h3>
<div class="photos">
<figure><img src="images/waorani-language-lesson.jpg" loading="lazy" alt="Students taking notes as Waorani instructors teach greetings from a whiteboard in an open-air forest classroom"><figcaption>Waorani language lesson</figcaption></figure>
<figure><img src="images/insect-net-briefing-forest.jpg" loading="lazy" alt="A faculty member briefing students holding sweep nets on a forest trail"><figcaption>Collection briefing, forest trail</figcaption></figure>
<figure><img src="images/students-canoe-amazon.jpg" loading="lazy" alt="Two students riding a supply-laden canoe on a wide Amazon river"><figcaption>By canoe to the field site</figcaption></figure>
<figure><img src="images/achiote-face-painting.jpg" loading="lazy" alt="A Waorani elder painting achiote designs around a student's eyes"><figcaption>Achiote, a Waorani welcome</figcaption></figure>
<figure><img src="images/community-planting.jpg" loading="lazy" alt="Students and community members planting stakes together in a forest garden"><figcaption>Community planting project</figcaption></figure>
<figure><img src="images/parrot-in-hand.jpg" loading="lazy" alt="A green parrot perched on a student's outstretched hand"><figcaption>A local research assistant</figcaption></figure>
</div>
</section>

<section id="program">
<p class="eyebrow">The program</p>
<h2>Four aims, one small country</h2>
<p class="sub">Everything in the itinerary hangs off these four threads, and each partner is asked
to propose program content against them rather than just quote a price.</p>
<ol class="fancy">
<li>Engagement with the history and culture of Ecuador, from pre-Columbian through post-colonial to the modern era.</li>
<li>The full range of biomes within a small national footprint: upper Amazon basin, cloud forest, highlands, glacial mountains, coastal regions, and tropical islands.</li>
<li>The water cycle, observed across those biomes, topographies, and geographies.</li>
<li>Extreme biodiversity, again within a small national footprint.</li>
</ol>

<h3>Who is traveling</h3>
<div class="tw"><table class="teams">
<thead><tr><th>Team</th><th class="num">Students</th><th class="num">Non-students</th><th class="num">Total</th></tr></thead>
<tbody>
<tr><td class="topic">Engineering</td><td class="num">10</td><td class="num">2</td><td class="num">12</td></tr>
<tr><td class="topic">Linguistics</td><td class="num">8</td><td class="num">3</td><td class="num">11</td></tr>
<tr><td class="topic">Biology</td><td class="num">12</td><td class="num">4</td><td class="num">16</td></tr>
<tr><td class="topic">All teams</td><td class="num">30</td><td class="num">9</td><td class="num">39</td></tr>
</tbody></table></div>
<p class="caption">Headcounts are best estimates. Final numbers will be confirmed once the program is locked.</p>
</section>

<section id="calendar">
<p class="eyebrow">Calendar</p>
<h2>Six weeks at a glance</h2>
<p class="sub">Each day is colored by the partner responsible. E, B, and L mark the Engineering,
Biology, and Linguistics teams when they are apart. Dashed outlines are Gal&aacute;pagos dates
still to be proposed by USFQ.</p>
<div class="legend">
<span class="chip usfq">USFQ</span>
<span class="chip iy">Iyarina Field School</span>
<span class="chip nx">Nature Experience</span>
<span class="chip byu">BYU</span>
<span class="chip pend" style="color:var(--muted)">dates pending proposal</span>
</div>
<div class="tw">
{calendar_html}
</div>
</section>

<section id="partners">
<p class="eyebrow">Partners</p>
<h2>Who runs what</h2>
<p class="sub">Three requests for proposal were drafted on August 27, 2026, one per partner, and
re-scoped on September 4: USFQ covers the campus day, the Tandayapa station, and the Gal&aacute;pagos,
while BYU runs the other Quito days, Otavalo, and the June 14 overnight directly. Each RFP asks the
partner to propose program content against the academic aims, to price in whatever structure suits
them, and to itemize what the price excludes so an all-in student cost can be built.</p>
{partners_html}
</section>

<section id="students">
<p class="eyebrow">For students</p>
<h2>Courses, cost, and how to apply</h2>
<p class="sub">From the BYU International Study Programs flyer for Spring 2027. Students apply at
kennedy.byu.edu/isp-apply; the application deadline is <strong>October 16</strong>, with interviews
after the application is complete.</p>

<h3>Courses (6 credits)</h3>
<p>Everyone takes UNIV 210R, Topics in Global and Cultural Awareness. Each student adds one
disciplinary course: UNIV 216R (Topics in Biological Sciences), Bio 120 (Field Biology),
CCE 120 (Sustainable Infrastructure), or Ling 110 (Introduction to Human Language) &mdash;
each carrying GE credit, and major credit for Biology, Civil and Construction, and Linguistics
students respectively. Accepted students also take IAS 201R, a one-credit cross-cultural
preparation course, in the second block of winter 2027.</p>

<h3>Cost</h3>
<p>The preliminary program fee is <strong>$5,500 to $5,900</strong> for the base trip, or
<strong>$6,900 to $7,300</strong> with the optional Gal&aacute;pagos experience. That includes
undergraduate tuition, housing, most meals, and international health insurance; it does not
include airfare, some meals, or personal expenses. Students book their own flights through
BYU Travel. Regular scholarships, Pell Grants, and federal loans apply, and completing the
financial-aid section of the ISP application puts students in consideration for a study
abroad scholarship.</p>

<h3>Housing</h3>
<p>Field stations throughout Ecuador, with primitive cabin accommodations (limited electricity
and running water) during the Amazon legs. The program begins and ends in the historic district
of Quito.</p>

<h3>Faculty directors</h3>
<p>Seth Bybee (Biology), Andrew South (Civil and Construction Engineering), and George Handley
(Global Environmental Studies).</p>
<p class="caption">The ISP flyer lists approximate dates of May 19 to June 16, with the
Gal&aacute;pagos return about June 23; this site shows the working operational plan
(May 15 to June 21, with the Gal&aacute;pagos group home Monday, June 21), which the
co-directors are reconciling with the published listing.</p>
{FOOT}
</section>


"""

itinerary_body = f"""
<header class="hero small">
<p class="eyebrow">Day by day &middot; May 15 to June 21, 2027</p>
<h1>One row per day, straight from the master schedule</h1>
<p class="lede">The colored band under each activity shows the partner responsible for that team
that day. Sundays keep mornings free for a BYU-led worship service, with light cultural or
reflective activities in the afternoon.</p>
<p class="caption">Updated {UPDATED}.</p>
</header>

<section id="itinerary">
<div class="legend">
<span><span class="sw" style="background:var(--usfq)"></span>USFQ</span>
<span><span class="sw" style="background:var(--iy)"></span>Iyarina Field School</span>
<span><span class="sw" style="background:var(--nx)"></span>Nature Experience</span>
<span><span class="sw" style="background:var(--byu)"></span>BYU</span>
</div>
<div class="tw"><table>
<thead><tr><th>Date</th><th>Engineering</th><th>Linguistics</th><th>Biology</th><th>Notes</th></tr></thead>
<tbody>
{itinerary_table}
</tbody></table></div>
{FOOT}
</section>
"""

OUT.write_text(shell("Ecuador Sustainable Development & Biodiversity", None, index_body), encoding="utf-8")
OUT2 = Path(__file__).parent / "itinerary.html"
OUT2.write_text(shell("Day by Day, Ecuador Sustainable Development & Biodiversity", "Day by day", itinerary_body), encoding="utf-8")
print(f"wrote {OUT} and {OUT2}")
