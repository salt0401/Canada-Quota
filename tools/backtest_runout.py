"""Backtest the run-out rules on finished quarters (prototype).

For each finished quarter in the weekly workbook, re-run the estimate as it
would have looked on every weekly reading, then compare it with what really
happened AFTER that reading (cancellations can reopen a quota that filled):
  - "filled": a later weekly reading in the quarter at 99.9%+ used, or the
    official final CSV for that quarter (still listed on the GAC landing
    page) at 99.9%+ used;
  - fill date: the next weekly reading at 99.9%+ (so it is only known to
    within a week).
The baseline is "it will fill" said every time: a rule worth showing has to
beat it.

The official final CSVs are downloaded to <data>/archive/ and kept, so the
result can be checked again later.

    python tools/backtest_runout.py [--snapshots DIR]
"""
from __future__ import annotations

import argparse
import statistics
import sys
from datetime import date
from pathlib import Path
from urllib.parse import urljoin, urlparse

from bs4 import BeautifulSoup

REPO = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO))
import canada_trq_tracker as t  # noqa: E402
import runout as r  # noqa: E402

DEFAULT_SNAPSHOTS = Path(r"C:\DataScienceProject\_data\canadaquota\snapshots")
FULL = 1 - r.ALMOST_USED_UP_SHARE
FILL_CALLS = {r.RUN_OUT}
NO_FILL_CALLS = {r.MAY_NOT_FILL, r.HELD_AT_CAP, r.NO_RECENT_USE}


def archived_csv_links(landing_html: str) -> dict[tuple[str, date], str]:
    """(group, quarter start) -> official CSV URL, for every quarter listed."""
    rows: dict[str, dict] = {}
    for a in BeautifulSoup(landing_html, "lxml").find_all("a", href=True):
        href = urljoin(t.LANDING_URL, a["href"].strip())
        base = href.rsplit("/", 1)[-1]
        if not base.upper().startswith("TRQ_"):
            continue
        stem = base.rsplit(".", 1)[0].upper()
        row = rows.setdefault(stem, {})
        text = a.get_text(" ", strip=True)
        if t._parse_quarter_label(text):
            row["start"] = t._parse_quarter_label(text)[1]
        elif text.replace(" ", "").upper() == "[.CSV]" and href.lower().endswith(".csv"):
            row["csv"] = href
    out = {}
    for stem, row in rows.items():
        if "start" in row and "csv" in row:
            host = urlparse(row["csv"]).hostname or ""
            if host == "gc.ca" or host.endswith(".gc.ca"):  # same rule as discovery
                out[("NFTA" if "NFTA" in stem else "FTA", row["start"])] = row["csv"]
    return out


def final_official(url: str, archive: Path) -> dict[str, dict]:
    archive.mkdir(parents=True, exist_ok=True)
    path = archive / url.rsplit("/", 1)[-1]
    if not path.exists():
        resp = t.SESSION.get(url, timeout=t.CSV_TIMEOUT)
        resp.raise_for_status()
        path.write_bytes(resp.content)
    return r.read_official_csv(path.read_bytes().decode("utf-8", errors="replace"))


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--workbook", type=Path, default=REPO / "data" / "canada_trq_tracker.xlsx")
    ap.add_argument("--snapshots", type=Path, default=DEFAULT_SNAPSHOTS)
    ap.add_argument("--window", type=int, default=r.PACE_WINDOW_DAYS, help="pace window in days")
    ap.add_argument("--quiet", action="store_true", help="totals only, no list of wrong calls")
    args = ap.parse_args(argv)
    r.PACE_WINDOW_DAYS = args.window  # sensitivity runs only; the module default stays 14

    landing_path = sorted(args.snapshots.glob("*/landing.html"))[-1]
    landing = landing_path.read_bytes().decode("utf-8", errors="replace")
    quarter_end = r.official_quarter_dates(landing)
    links = archived_csv_links(landing)
    archive = args.snapshots.parent / "archive"

    weekly = r.series_from_workbook(args.workbook)
    today = date.today()
    finished = sorted({(g, st) for g, st, _ in weekly if quarter_end.get((g, st), today) < today})

    all_rows = []
    for group, start in finished:
        final = final_official(links[(group, start)], archive)
        for (g, st, product), s in sorted(weekly.items()):
            if (g, st) != (group, start):
                continue
            s.quarter_end = quarter_end[(g, st)]
            fin = final.get(product)
            for o in s.observations:
                if o.day > s.quarter_end or o.used >= FULL:
                    continue
                # The question at this reading: will it be full again before the
                # quarter ends? (Cancellations can reopen a quota that filled.)
                later = [x for x in s.observations if o.day < x.day <= s.quarter_end]
                fill_obs = next((x for x in later if x.used >= FULL), None)
                filled = fill_obs is not None or (fin is not None and fin["used"] >= FULL)
                e = r.estimate(s, as_of=o.day)
                err = (e.run_out - fill_obs.day).days if (e.run_out and fill_obs) else None
                all_rows.append(dict(group=g, start=st, product=product, as_of=o.day, status=e.status,
                                     run_out=e.run_out, filled=filled,
                                     fill_day=fill_obs.day if fill_obs else None,
                                     final_used=fin["used"] if fin else None, err=err))

    def summary(label, rows):
        calls = [x for x in rows if x["status"] in FILL_CALLS | NO_FILL_CALLS]
        right = sum((x["status"] in FILL_CALLS) == x["filled"] for x in calls)
        always_fill = sum(x["filled"] for x in calls)  # baseline: "it will fill" every time
        errs = [abs(x["err"]) for x in calls if x["err"] is not None]
        print(f"\n=== {label}")
        print(f"  estimates: {len(rows)}; fill/no-fill calls: {len(calls)}; right: {right}/{len(calls)}"
              f"; baseline 'always fill' right: {always_fill}/{len(calls)}"
              f"; not enough data: {sum(x['status'] == r.NOT_ENOUGH_DATA for x in rows)}")
        if errs:
            print(f"  run-out date vs next full weekly reading: median {statistics.median(errs):.0f} days "
                  f"off; within 7 days {sum(e <= 7 for e in errs)}/{len(errs)}")
        return calls

    print(f"pace window: {r.PACE_WINDOW_DAYS} days")
    for group, start in finished:
        rows = [x for x in all_rows if (x["group"], x["start"]) == (group, start)]
        calls = summary(f"{group} quarter from {start} (ends {quarter_end[(group, start)]})", rows)
        if args.quiet:
            continue
        for x in calls:
            if (x["status"] in FILL_CALLS) != x["filled"]:
                print(f"  WRONG  {x['product']:<20} as of {x['as_of']}: {x['status']}"
                      f"{' ' + str(x['run_out']) if x['run_out'] else ''}; actually "
                      f"{'filled ' + str(x['fill_day'] or 'by the end') if x['filled'] else 'did not fill'}"
                      f" (official final {x['final_used']:.2%})")
    summary("ALL finished quarters", all_rows)
    return 0


if __name__ == "__main__":
    sys.exit(main())
