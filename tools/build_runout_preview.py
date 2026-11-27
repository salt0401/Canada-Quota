"""Build the run-out estimate preview workbook for Laura (prototype).

Reads the published weekly workbook and the daily snapshots; writes one new
.xlsx OUTSIDE the repository. Touches nothing the Monday run uses.

    python tools/build_runout_preview.py [--snapshots DIR] [--out DIR]
"""
from __future__ import annotations

import argparse
import sys
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

REPO = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO))
import canada_trq_tracker as t  # noqa: E402
import runout as r  # noqa: E402

DEFAULT_SNAPSHOTS = Path(r"C:\DataScienceProject\_data\canadaquota\snapshots")
DEFAULT_OUT = Path(r"C:\DataScienceProject\_data\canadaquota\preview")
GROUP_LABEL = {"NFTA": "Non-FTA (Table 1)", "FTA": "FTA (Table 2)"}
STATUS_LABEL = {
    r.USED_UP: "Used up",
    r.ALMOST_USED_UP: "Almost used up",
    r.HELD_AT_CAP: "Held at country cap",
    r.RUN_OUT: "Estimated to run out",
    r.MAY_NOT_FILL: "May not fill this quarter",
    r.NO_RECENT_USE: "No recent use",
    r.NOT_ENOUGH_DATA: "Not enough history yet",
}
STATUS_FILL = {
    r.USED_UP: "D9D9D9", r.ALMOST_USED_UP: "D9D9D9", r.HELD_AT_CAP: "FFE699", r.RUN_OUT: "F8CBAD",
    r.MAY_NOT_FILL: "DDEBF7", r.NO_RECENT_USE: "FFFFFF", r.NOT_ENOUGH_DATA: "FFFFFF",
}


def d(x: date) -> str:
    return f"{x.day} {x:%b %Y}"


def short(x: date) -> str:
    return f"{x.day} {x:%b}"


def join(names: list[str]) -> str:
    return names[0] if len(names) == 1 else ", ".join(names[:-1]) + " and " + names[-1]


def notes(e: r.Estimate, s: r.QuotaSeries) -> str:
    parts = []
    if e.status == r.ALMOST_USED_UP:
        left = (f"{e.remaining_kgm / 1000:,.1f} t" if e.remaining_kgm >= 1000
                else f"{e.remaining_kgm:,.0f} kg")
        parts.append(f"{left} left (official).")
    if e.capped and e.status not in (r.USED_UP, r.ALMOST_USED_UP):
        parts.append(f"{join(e.capped)} {'is' if len(e.capped) == 1 else 'are'} at the "
                     f"{s.max_share:.0%} country cap, so no more permits for "
                     f"{'it' if len(e.capped) == 1 else 'them'} this quarter (Notice 1163 §3.4).")
    others = sum(e.growing.values())
    if e.status == r.HELD_AT_CAP:
        parts.append(f"{e.remaining_kgm / 1000:,.0f} t remain, open only to other countries, which added "
                     f"{others * 100:.1f} percentage points a week. It can jump if another country "
                     f"takes out large permits at once.")
    elif e.status == r.RUN_OUT:
        top = sorted(e.growing.items(), key=lambda kv: -kv[1])[:3]
        pace = ", ".join(f"{c} +{p * 100:.1f}" for c, p in top)
        parts.append(f"At the recent pace ({pace} percentage points a week), it runs out around "
                     f"{d(e.run_out)}. The quarter ends {d(s.quarter_end)}.")
    elif e.status == r.MAY_NOT_FILL:
        parts.append(f"At the recent pace it would reach about {e.projected_end:.0%} by {d(s.quarter_end)}.")
        if e.ceiling is not None and e.ceiling < 0.995:
            parts.append(f"Even if every country now importing reached its cap, use would stop "
                         f"near {e.ceiling:.0%}.")
    elif e.status == r.NO_RECENT_USE:
        parts.append("No country under its cap took out new permits in this period.")
    elif e.status == r.NOT_ENOUGH_DATA:
        parts.append(f"Readings for this class start {d(s.observations[0].day)}; an estimate needs at "
                     f"least {r.MIN_WINDOW_DAYS} days of history.")
    if e.cancelled:
        parts.append(f"Shares fell for {join(e.cancelled)}: permits cancelled or amended "
                     f"(§4.2.8, §4.2.15).")
    return " ".join(parts)


def estimate_rows(current: dict) -> list:
    tracked = list(t.TRACKED_PRODUCTS)
    rows, others = [], []
    for (group, _start, product), s in current.items():
        (rows if product in tracked else others).append((product, group, s))
    order = {g: i for i, g in enumerate(r.GROUPS)}
    rows.sort(key=lambda x: (tracked.index(x[0]), order[x[1]]))
    others.sort(key=lambda x: (x[2].item_number or 99, order[x[1]]))
    return rows, others


def write_estimates(ws, current: dict, data_dates: dict, quarter: tuple[date, date]):
    ws.title = "Run-out estimate"
    bold = Font(bold=True)
    ws["A1"] = "Canada steel TRQ: when each quota may run out (draft for comment)"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = (f"Quarter {d(quarter[0])} to {d(quarter[1])}. Used and Remaining are the official "
                f"figures from Global Affairs Canada, data dated "
                + "; ".join(f"{GROUP_LABEL[g]} {d(x)}" for g, x in sorted(data_dates.items())) + ".")
    ws["A3"] = ("Status, run-out dates and quarter-end figures are estimates from the recent pace. "
                "See 'How to read this' for the rules and their limits.")
    header = ["Product", "Group", "Item", "Quota (t)", "Country cap", "Used (official)",
              "Remaining (t, official)", "Status", "Estimated run-out", "Projected at quarter end",
              "Countries at cap", "Pace measured over", "Notes"]
    ws.append([])
    ws.append(header)
    for c in ws[5]:
        c.font = bold
        c.alignment = Alignment(wrap_text=True, vertical="top")
    tracked, others = estimate_rows(current)

    def put(product, group, s):
        e = r.estimate(s)
        window = (f"{short(e.window[0])} to {short(e.window[1])} ({(e.window[1] - e.window[0]).days} days)"
                  if e.window else "")
        ws.append([product, GROUP_LABEL[group], s.item_number, s.max_quota_kgm / 1000, s.max_share,
                   e.used, e.remaining_kgm / 1000, STATUS_LABEL[e.status],
                   d(e.run_out) if e.run_out else "",
                   e.projected_end if e.projected_end is not None else "",
                   ", ".join(e.capped), window, notes(e, s)])
        row = ws.max_row
        ws.cell(row=row, column=8).fill = PatternFill("solid", fgColor=STATUS_FILL[e.status])
        for col, fmt in ((4, "#,##0"), (5, "0%"), (6, "0.00%"), (7, "#,##0.0"), (10, "0%")):
            ws.cell(row=row, column=col).number_format = fmt
        for col in range(1, 14):
            ws.cell(row=row, column=col).alignment = Alignment(wrap_text=True, vertical="top")
        return e

    results = [(p, g, put(p, g, s)) for p, g, s in tracked]
    ws.append([])
    ws.append(["Other product classes (not in the current tracker; history starts with the daily readings)"])
    ws.cell(row=ws.max_row, column=1).font = bold
    results += [(p, g, put(p, g, s)) for p, g, s in others]

    for col, width in zip("ABCDEFGHIJKLM", (24, 17, 6, 11, 9, 10, 13, 22, 14, 13, 22, 20, 70)):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "B6"
    return results


def write_quarter_start(ws, merged: dict):
    ws.title = "Start of quarter"
    ws.append(["How much was already used early in each quarter (Laura's 8 products)"])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append(["Day 1 is the quarter's first day. Readings were weekly until 26 Nov 2026, so the "
               "nearest reading is shown with its day number. No quarter has a day-1 reading yet; "
               "with daily readings, the quarter starting 30 Dec 2026 will be the first."])
    ws.append([])
    ws.append(["Quarter", "Product", "Group", "First reading", "Used then",
               "Reading near day 7", "Used then", "Reading near day 30", "Used then"])
    for c in ws[4]:
        c.font = Font(bold=True)
    tracked = list(t.TRACKED_PRODUCTS)
    keys = sorted((k for k in merged if k[2] in tracked),
                  key=lambda k: (k[1], tracked.index(k[2]), r.GROUPS.index(k[0])))

    def near(s, target, slack):
        best = None
        for o in s.observations:
            day_no = (o.day - s.quarter_start).days + 1
            if abs(day_no - target) <= slack and (best is None or abs(day_no - target) < abs(best[0] - target)):
                best = (day_no, o)
        return best

    for k in keys:
        s = merged[k]
        first = s.observations[0]
        row = [f"{d(s.quarter_start)} to {d(s.quarter_end)}", k[2], GROUP_LABEL[k[0]],
               f"Day {(first.day - s.quarter_start).days + 1} ({short(first.day)})", first.used]
        for target, slack in ((7, 3), (30, 4)):
            hit = near(s, target, slack)
            row += ([f"Day {hit[0]} ({short(hit[1].day)})", hit[1].used] if hit else ["no reading", ""])
        ws.append(row)
        for col in (5, 7, 9):
            ws.cell(row=ws.max_row, column=col).number_format = "0.0%"
    for col, width in zip("ABCDEFGHI", (30, 20, 17, 16, 10, 18, 10, 19, 10)):
        ws.column_dimensions[col].width = width
    ws["A2"].alignment = Alignment(wrap_text=False)


def write_how_to_read(ws):
    ws.title = "How to read this"
    lines = [
        ("How to read this sheet", True),
        ("This is a draft to see whether estimates like these are useful. Please strike out anything "
         "that is not needed.", False),
        ("", False),
        ("What each status means", True),
        ("Used up: the official remaining quota is zero.", False),
        ("Almost used up: under 0.1% of the quota is left officially; the tonnes left are in the notes.",
         False),
        ("Held at country cap: one or more countries have reached their maximum share, and the "
         "countries still under their cap are adding less than 0.5 percentage points a week. No date "
         "is given, because the figure can sit still for weeks and then jump when another country "
         "takes out large permits at once (non-FTA Hot-Rolled Sheet went from 42% to 83% in the week "
         "to 16 Nov 2026, when Egypt reached the 41% cap).", False),
        ("Estimated to run out: each country still under its cap keeps its pace over the last 14 days, "
         "but never goes past its own cap. The date is when the total would reach 100%.", False),
        ("May not fill this quarter: on the same projection, 100% is not reached by the quarter's last "
         "day. Unused quota does not carry over (Notice 1163 §3.5).", False),
        ("No recent use: no country is at its cap and none took out new permits in the period.", False),
        ("Not enough history yet: fewer than 7 days of readings. The official figures are still shown.",
         False),
        ("", False),
        ("Official rules the estimates rely on (Notice to Importers 1163, Global Affairs Canada)", True),
        ("§3.4: each country may use at most its maximum share; permits stop when it is reached or the "
         "quota is used up, whichever comes first.", False),
        ("§4.2.2: permits may be requested up to 15 days before the expected entry date, so a quarter "
         "can be partly used before it starts.", False),
        ("§4.2.7: quota counts as used when the permit is issued, not when the steel arrives.", False),
        ("§4.2.8 and §4.2.15: unused permits are cancelled and over-sized ones amended, so a figure can "
         "go down.", False),
        ("", False),
        ("Limits of the data", True),
        ("Until 26 Nov 2026 the history is the weekly Monday reading of 8 products. From 26 Nov the "
         "official files are saved daily for all 23 classes, dated by the government's own update "
         "time.", False),
        ("Weekly readings carry the download date, which can be a few days after the data date.", False),
        ("Four weekly readings (28 Sep to 19 Oct 2026) are missing and cannot be recovered.", False),
        ("The thresholds (0.1 percentage point from the cap counts as at the cap; under 0.5 a week "
         "counts as not moving; a 14-day window) are judgement calls, not official rules.", False),
        ("", False),
        ("How reliable the estimates have been", True),
        ("Tested on the two finished quarters (26 Mar to 27 Jun and 28 Jun to 29 Sep 2026) by re-running "
         "the rules on each weekly reading and comparing with what happened. The fill / no-fill call was "
         "right 174 times out of 261 (67%); simply assuming every quota fills would have been right 57% "
         "of the time.", False),
        ("Non-FTA: right 106 of 138 times, because many non-FTA quotas stall at a country cap. FTA: right "
         "only 68 of 123 times, worse than assuming they fill (101 of 123): FTA quotas often fill in a "
         "burst after quiet weeks, so treat 'May not fill' for an FTA quota with caution.", False),
        ("Run-out dates were a median of 8 days from the week the quota actually filled; half were within "
         "a week. The history was weekly, so daily readings may do better.", False),
    ]
    for text, is_heading in lines:
        ws.append([text])
        cell = ws.cell(row=ws.max_row, column=1)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        if is_heading:
            cell.font = Font(bold=True, size=12 if ws.max_row > 1 else 13)
    ws.column_dimensions["A"].width = 120


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--workbook", type=Path, default=REPO / "data" / "canada_trq_tracker.xlsx")
    ap.add_argument("--snapshots", type=Path, default=DEFAULT_SNAPSHOTS)
    ap.add_argument("--out", type=Path, default=DEFAULT_OUT)
    args = ap.parse_args(argv)

    snaps = r.observations_from_snapshots(args.snapshots)
    if not snaps:
        print(f"No snapshots under {args.snapshots}; run tools/daily_snapshot.py first.", file=sys.stderr)
        return 1
    merged = r.merge(r.series_from_workbook(args.workbook), snaps)
    landing = sorted(args.snapshots.glob("*/landing.html"))
    if landing:
        official = r.official_quarter_dates(landing[-1].read_bytes().decode("utf-8", errors="replace"))
        for (group, start, _), s in merged.items():
            s.quarter_end = official.get((group, start), s.quarter_end)

    today = date.today()
    start = max(k[1] for k in snaps if k[1] <= today)
    current = {k: s for k, s in merged.items() if k[1] == start}
    data_dates = {k[0]: s.observations[-1].day for k, s in current.items()}
    quarter = (start, next(iter(current.values())).quarter_end)

    wb = Workbook()
    results = write_estimates(wb.active, current, data_dates, quarter)
    write_quarter_start(wb.create_sheet(), merged)
    write_how_to_read(wb.create_sheet())
    args.out.mkdir(parents=True, exist_ok=True)
    path = args.out / f"Canada TRQ run-out estimate - draft {today.isoformat()}.xlsx"
    wb.save(path)

    print(f"Wrote {path}")
    for product, group, e in results:
        extra = d(e.run_out) if e.run_out else (f"{e.projected_end:.0%} at end" if e.projected_end else "")
        print(f"  {group:<4} {product:<36} used {e.used:7.2%}  {STATUS_LABEL[e.status]:<26} "
              f"{extra:<14} capped: {', '.join(e.capped)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
