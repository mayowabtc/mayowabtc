#!/usr/bin/env python3
"""
Livescore.in match filter.

Finds today's (or another day's) scheduled football matches where:
  * one team has had Over 2.5 goals in at least 4 of its last 5 LEAGUE matches, and
  * the other team has had Both Teams To Score in at least 4 of its last 5 LEAGUE matches.
The match must have pre-match odds on livescore.in.

The results are written to an Excel workbook and a PDF report.

Usage:
    python3 livescore_filter.py                 # today
    python3 livescore_filter.py --day 1         # tomorrow
    python3 livescore_filter.py --outdir output
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import time
import urllib.error
import urllib.request
from concurrent.futures import ThreadPoolExecutor

FEED = "https://50.flashscore.ninja/50/x/feed/"
ODDS = "https://global.ds.lsapp.eu/odds/pq_graphql?_hash=oce&eventId={}&projectId=50&geoIpCode=GB&geoIpSubdivisionCode=GB"
FEED_HEADERS = {
    "User-Agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36",
    "Referer": "https://www.livescore.in/",
    "x-fsign": "SW9D1eZo",  # public key the livescore.in web page sends with every feed request
}
MATCH_URL = "https://www.livescore.in/match/{}/#/match-summary"

# Competitions that are NOT league matches.
NON_LEAGUE_WORDS = (
    "cup", "copa", "coppa", "pokal", "coupe", "taça", "taca", "beker", "kupa", "puchar",
    "pohár", "pohar", "cupa", "kupok", "trophy", "shield", "super cup", "supercup", "supercopa",
    "supercoppa", "friendly", "friendlies", "charity", "community", "fa trophy", "kubok",
)
NON_LEAGUE_ABBR = {"CF", "CUP", "FR", "SC"}
INTERNATIONAL_REGIONS = {
    "world", "europe", "africa", "asia", "south america", "north & central america",
    "australia & oceania",
}

LAST_N = 5
NEED = 4


# --------------------------------------------------------------------------- http
def get(url: str, headers=None, tries: int = 4) -> str:
    for attempt in range(tries):
        try:
            req = urllib.request.Request(url, headers=headers or FEED_HEADERS)
            with urllib.request.urlopen(req, timeout=30) as r:
                return r.read().decode("utf-8")
        except (urllib.error.URLError, TimeoutError) as e:
            if attempt == tries - 1:
                raise
            time.sleep(1.5 * (attempt + 1))
    return ""


def parse_records(text: str):
    """Livescore feed: records separated by '¬~', fields 'KEY÷value' separated by '¬'."""
    for rec in text.split("¬~"):
        d = {}
        for field in rec.split("¬"):
            if "÷" in field:
                k, v = field.split("÷", 1)
                d.setdefault(k, v)
        if d:
            yield d


# --------------------------------------------------------------------------- fixtures
def fixtures(day: int):
    text = get(f"{FEED}f_1_{day}_1_en-gb_1")
    league = None
    out = []
    for d in parse_records(text):
        if "ZA" in d:
            league = d["ZA"]
        elif "AA" in d:
            if d.get("AB") != "1":  # 1 = not started
                continue
            out.append({
                "id": d["AA"],
                "start": int(d["AD"]),
                "league": league,
                "home": d.get("AE", ""),
                "away": d.get("AF", ""),
            })
    return out


# --------------------------------------------------------------------------- form
def is_league(m: dict) -> bool:
    name = m["competition"].lower()
    if m["abbr"].upper() in NON_LEAGUE_ABBR:
        return False
    if m["country"].lower() in INTERNATIONAL_REGIONS:
        return False
    return not any(w in name for w in NON_LEAGUE_WORDS)


def team_histories(match_id: str):
    """Returns ([home matches], [away matches]) newest first, from the 'Overall' H2H tab."""
    text = get(f"{FEED}df_hh_1_{match_id}")
    overall = text.split("¬~KA÷")[1] if "¬~KA÷" in text else ""
    blocks = overall.split("¬~KB÷")[1:3]  # 'Last matches: <home>', 'Last matches: <away>'
    teams = []
    for blk in blocks:
        rows = []
        for d in parse_records("¬~" + blk):
            if "KC" not in d or d.get("AC") != "3":  # 3 = finished
                continue
            try:
                hg, ag = int(d["KU"]), int(d["KT"])
            except (KeyError, ValueError):
                continue
            rows.append({
                "date": dt.datetime.fromtimestamp(int(d["KC"]), dt.timezone.utc).strftime("%d.%m.%y"),
                "ts": int(d["KC"]),
                "competition": d.get("KF", ""),
                "abbr": d.get("KI", ""),
                "country": d.get("KH", ""),
                "home": d.get("KJ", "").lstrip("*"),
                "away": d.get("KK", "").lstrip("*"),
                "hg": hg, "ag": ag,
            })
        rows.sort(key=lambda r: -r["ts"])
        teams.append(rows)
    while len(teams) < 2:
        teams.append([])
    return teams[0], teams[1]


def form(rows):
    last = [r for r in rows if is_league(r)][:LAST_N]
    over = sum(1 for r in last if r["hg"] + r["ag"] > 2)
    btts = sum(1 for r in last if r["hg"] > 0 and r["ag"] > 0)
    return last, over, btts


# --------------------------------------------------------------------------- odds
def odds(match_id: str):
    try:
        data = json.loads(get(ODDS.format(match_id), headers={
            "User-Agent": FEED_HEADERS["User-Agent"], "Referer": FEED_HEADERS["Referer"]}))
        d = data["data"]["findOddsByEventId"]
    except Exception:
        return None
    if not d or not d.get("odds"):
        return None
    names = {b["bookmaker"]["id"]: b["bookmaker"]["name"] for b in d["settings"]["bookmakers"]}
    order = [b["bookmaker"]["id"] for b in sorted(
        d["settings"]["bookmakers"], key=lambda b: -(b.get("numOrder") or 0))]
    by_bm: dict = {}
    for o in d["odds"]:
        if o["bettingScope"] == "FULL_TIME":
            by_bm.setdefault(o["bookmakerId"], {})[o["bettingType"]] = o["odds"]
    candidates = [b for b in order if "HOME_DRAW_AWAY" in by_bm.get(b, {})]
    candidates += [b for b in by_bm if "HOME_DRAW_AWAY" in by_bm[b] and b not in candidates]
    if not candidates:
        return None
    bm = candidates[0]
    mk = by_bm[bm]
    hda = [x["value"] for x in mk["HOME_DRAW_AWAY"]]
    if len(hda) < 3 or not any(hda):
        return None
    res = {"bookmaker": names.get(bm, str(bm)), "1": hda[0], "2": hda[1], "X": hda[2],
           "o25": "", "btts": ""}
    # 1X2 list order is home, away, draw (draw has no participant id)
    for x in mk["HOME_DRAW_AWAY"]:
        if x.get("eventParticipantId") is None:
            res["X"] = x["value"]
    for x in mk.get("OVER_UNDER", []):
        if (x.get("handicap") or {}).get("value") == "2.5" and x.get("selection") == "OVER":
            res["o25"] = x["value"]
    for x in mk.get("BOTH_TEAMS_TO_SCORE", []):
        if x.get("bothTeamsToScore") is True:
            res["btts"] = x["value"]
    return res


# --------------------------------------------------------------------------- main logic
def evaluate(m):
    try:
        h_rows, a_rows = team_histories(m["id"])
    except Exception as e:
        return {**m, "error": str(e)}
    h_last, h_over, h_btts = form(h_rows)
    a_last, a_over, a_btts = form(a_rows)
    m.update(h_last=h_last, h_over=h_over, h_btts=h_btts,
             a_last=a_last, a_over=a_over, a_btts=a_btts)
    if len(h_last) < LAST_N or len(a_last) < LAST_N:
        m["qualifies"] = False
        return m
    patterns = []
    if h_over >= NEED and a_btts >= NEED:
        patterns.append(f"{m['home']} Over 2.5 ({h_over}/5) + {m['away']} BTTS ({a_btts}/5)")
    if a_over >= NEED and h_btts >= NEED:
        patterns.append(f"{m['away']} Over 2.5 ({a_over}/5) + {m['home']} BTTS ({h_btts}/5)")
    m["patterns"] = patterns
    m["qualifies"] = bool(patterns)
    if m["qualifies"]:
        m["odds"] = odds(m["id"])
    return m


def fmt_last(rows):
    return ", ".join(f"{r['hg']}-{r['ag']}" for r in rows)


# --------------------------------------------------------------------------- output
def write_excel(path, matches, day_label, scanned):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "Qualifying Matches"
    head_fill = PatternFill("solid", fgColor="1F4E78")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws["A1"] = f"Livescore.in filter – matches on {day_label}"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = (f"Rule: one team ≥4/5 last league games Over 2.5 AND the other team ≥4/5 last league games "
                f"BTTS. Matches without odds excluded. Scanned {scanned} scheduled matches; "
                f"{len(matches)} qualify. Times in UTC.")
    ws["A2"].alignment = Alignment(wrap_text=True)
    ws.merge_cells("A2:T2")
    ws.row_dimensions[2].height = 32

    cols = ["Time (UTC)", "League", "Home", "Away", "Pattern",
            "Home O2.5 (of 5)", "Home BTTS (of 5)", "Home last 5 league",
            "Away O2.5 (of 5)", "Away BTTS (of 5)", "Away last 5 league",
            "1", "X", "2", "Over 2.5", "BTTS Yes", "Bookmaker", "Link"]
    r0 = 4
    for c, name in enumerate(cols, 1):
        cell = ws.cell(row=r0, column=c, value=name)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    for i, m in enumerate(matches, 1):
        o = m["odds"]
        row = [dt.datetime.fromtimestamp(m["start"], dt.timezone.utc).strftime("%H:%M"),
               m["league"], m["home"], m["away"], "\n".join(m["patterns"]),
               m["h_over"], m["h_btts"], fmt_last(m["h_last"]),
               m["a_over"], m["a_btts"], fmt_last(m["a_last"]),
               _num(o["1"]), _num(o["X"]), _num(o["2"]), _num(o["o25"]), _num(o["btts"]),
               o["bookmaker"], MATCH_URL.format(m["id"])]
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=r0 + i, column=c, value=v)
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=c in (2, 5))
            if i % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="EEF3F8")
        link = ws.cell(row=r0 + i, column=len(cols))
        link.hyperlink = link.value
        link.value = "Open"
        link.font = Font(color="0563C1", underline="single")
    widths = [9, 30, 20, 20, 48, 9, 9, 24, 9, 9, 24, 7, 7, 7, 9, 9, 12, 8]
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = ws.cell(row=r0 + 1, column=3)
    if matches:
        ws.auto_filter.ref = f"A{r0}:{get_column_letter(len(cols))}{r0 + len(matches)}"

    # detail sheet
    ds = wb.create_sheet("Last 5 League Games")
    dcols = ["Match", "Team", "Date", "Competition", "Home", "Score", "Away", "Over 2.5", "BTTS"]
    for c, name in enumerate(dcols, 1):
        cell = ds.cell(row=1, column=c, value=name)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = head_fill
    r = 2
    for m in matches:
        for team, rows in ((m["home"], m["h_last"]), (m["away"], m["a_last"])):
            for g in rows:
                vals = [f"{m['home']} vs {m['away']}", team, g["date"], g["competition"],
                        g["home"], f"{g['hg']}-{g['ag']}", g["away"],
                        "Yes" if g["hg"] + g["ag"] > 2 else "No",
                        "Yes" if g["hg"] > 0 and g["ag"] > 0 else "No"]
                for c, v in enumerate(vals, 1):
                    ds.cell(row=r, column=c, value=v)
                r += 1
        r += 1
    for c, w in enumerate([36, 22, 10, 26, 22, 7, 22, 9, 7], 1):
        ds.column_dimensions[get_column_letter(c)].width = w
    ds.freeze_panes = "A2"
    wb.save(path)


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return v or ""


def _register_fonts():
    """Use DejaVu Sans when available so names like 'İstiklalspor' render correctly."""
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    base = "/usr/share/fonts/truetype/dejavu/"
    try:
        pdfmetrics.registerFont(TTFont("DejaVu", base + "DejaVuSans.ttf"))
        pdfmetrics.registerFont(TTFont("DejaVu-Bold", base + "DejaVuSans-Bold.ttf"))
        pdfmetrics.registerFontFamily("DejaVu", normal="DejaVu", bold="DejaVu-Bold",
                                      italic="DejaVu", boldItalic="DejaVu-Bold")
        return "DejaVu", "DejaVu-Bold"
    except Exception:
        return "Helvetica", "Helvetica-Bold"


def write_pdf(path, matches, day_label, scanned):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, Spacer, PageBreak

    doc = SimpleDocTemplate(path, pagesize=landscape(A4), leftMargin=10 * mm, rightMargin=10 * mm,
                            topMargin=10 * mm, bottomMargin=10 * mm,
                            title=f"Livescore.in filter {day_label}")
    font, bold = _register_fonts()
    ss = getSampleStyleSheet()
    for st in ss.byName.values():
        st.fontName = bold if "Title" in st.name or "Heading" in st.name else font
    small = ParagraphStyle("s", parent=ss["BodyText"], fontName=font, fontSize=6.8, leading=8.2)
    smallb = ParagraphStyle("sb", parent=small, fontName=bold, textColor=colors.white)
    story = [
        Paragraph(f"Livescore.in filter – matches on {day_label}", ss["Title"]),
        Paragraph(
            "Rule: one team has had <b>Over 2.5 goals in at least 4 of its last 5 league matches</b> and the "
            "other team has had <b>Both Teams To Score in at least 4 of its last 5 league matches</b>. "
            f"Matches without odds are excluded. Scanned {scanned} scheduled matches; "
            f"<b>{len(matches)} qualify</b>. Times are UTC. Odds are full-time pre-match prices.",
            ss["BodyText"]),
        Spacer(1, 4 * mm),
    ]
    head = ["Time", "League", "Home", "Away", "Pattern", "Home\nO2.5/BTTS", "Home last 5",
            "Away\nO2.5/BTTS", "Away last 5", "1", "X", "2", "O2.5", "BTTS"]
    data = [[Paragraph(h.replace("\n", "<br/>"), smallb) for h in head]]
    for m in matches:
        o = m["odds"]
        data.append([Paragraph(x, small) for x in [
            dt.datetime.fromtimestamp(m["start"], dt.timezone.utc).strftime("%H:%M"),
            m["league"], f'<link href="{MATCH_URL.format(m["id"])}">{m["home"]}</link>', m["away"],
            "<br/>".join(m["patterns"]),
            f"{m['h_over']} / {m['h_btts']}", fmt_last(m["h_last"]),
            f"{m['a_over']} / {m['a_btts']}", fmt_last(m["a_last"]),
            o["1"], o["X"], o["2"], o["o25"] or "-", o["btts"] or "-"]])
    if len(data) == 1:
        story.append(Paragraph("No match met the rule for this day.", ss["BodyText"]))
    else:
        widths = [12, 36, 25, 25, 52, 14, 24, 14, 24, 10, 10, 10, 10, 11]
        t = Table(data, colWidths=[w * mm for w in widths], repeatRows=1)
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#EEF3F8")]),
            ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#BFBFBF")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ]))
        story.append(t)

        story += [PageBreak(), Paragraph("Last 5 league games per team", ss["Heading2"])]
        dhead = ["Match", "Team", "Date", "Competition", "Home", "Score", "Away", "O2.5", "BTTS"]
        drows = [[Paragraph(h, smallb) for h in dhead]]
        for m in matches:
            for team, rows in ((m["home"], m["h_last"]), (m["away"], m["a_last"])):
                for g in rows:
                    drows.append([Paragraph(x, small) for x in [
                        f"{m['home']} vs {m['away']}", team, g["date"], g["competition"], g["home"],
                        f"{g['hg']}-{g['ag']}", g["away"],
                        "Yes" if g["hg"] + g["ag"] > 2 else "No",
                        "Yes" if g["hg"] > 0 and g["ag"] > 0 else "No"]])
        dt_ = Table(drows, colWidths=[w * mm for w in [58, 36, 16, 44, 36, 13, 36, 12, 12]], repeatRows=1)
        dt_.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#EEF3F8")]),
            ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#BFBFBF")),
        ]))
        story.append(dt_)
    doc.build(story)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--day", type=int, default=0, help="0 = today, 1 = tomorrow, ... (UTC-based day)")
    ap.add_argument("--outdir", default="output")
    ap.add_argument("--workers", type=int, default=6)
    args = ap.parse_args()

    date = (dt.datetime.now(dt.timezone.utc) + dt.timedelta(days=args.day)).date()
    day_label = date.strftime("%d %b %Y")
    fx = fixtures(args.day)
    print(f"{len(fx)} scheduled matches on {day_label}")

    with ThreadPoolExecutor(args.workers) as ex:
        results = list(ex.map(evaluate, fx))

    errors = [r for r in results if "error" in r]
    form_hits = [r for r in results if r.get("qualifies")]
    no_odds = [r for r in form_hits if not r.get("odds")]
    final = sorted([r for r in form_hits if r.get("odds")], key=lambda r: (r["start"], r["league"]))
    print(f"form rule met: {len(form_hits)}, without odds (dropped): {len(no_odds)}, "
          f"final: {len(final)}, fetch errors: {len(errors)}")

    os.makedirs(args.outdir, exist_ok=True)
    stem = os.path.join(args.outdir, f"livescore_matches_{date.isoformat()}")
    write_excel(stem + ".xlsx", final, day_label, len(fx))
    write_pdf(stem + ".pdf", final, day_label, len(fx))
    with open(stem + "_log.json", "w", encoding="utf-8") as f:
        json.dump({
            "date": date.isoformat(), "scanned": len(fx), "qualifying": len(final),
            "dropped_no_odds": [f"{r['home']} vs {r['away']} ({r['league']})" for r in no_odds],
            "fetch_errors": [f"{r['home']} vs {r['away']}: {r['error']}" for r in errors],
        }, f, indent=2, ensure_ascii=False)
    print("wrote", stem + ".xlsx", "and", stem + ".pdf")


if __name__ == "__main__":
    main()
