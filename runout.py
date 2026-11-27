"""Run-out estimates for Canada's steel TRQ (prototype).

Reads; never writes the Monday workbook. Answers, per quota: is it used up,
is it held at a country cap, or roughly when will it run out?

Official rules this relies on (Notice to Importers 1163, GAC, checked on the
official page 2026-10-30):
  §3.4   Each country may use at most the published maximum share of the
         quarter's quota; permits stop when the country reaches it or the
         quota is used up, whichever comes first. So a quota can stall far
         below 100% when its suppliers are at their caps.
  §3.5   No carry-over: every projection stops at the quarter's last day.
  §4.2.2 Permits may be requested up to 15 days before the expected entry
         date, so next quarter's quota starts filling inside this quarter.
  §4.2.7 Quota counts as used when the permit is issued, not on arrival.
  §4.2.8, §4.2.15 Unused permits are cancelled and over-sized ones amended,
         so a country's share can fall.

Official figures are shown as published (Part A used % and Remaining quota
KGM); only the run-out date and the quarter-end projection are estimates.

The thresholds below are judgement calls, not official rules.
"""
from __future__ import annotations

import csv
import io
import json
import re
from contextlib import contextmanager
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from email.utils import parsedate_to_datetime
from pathlib import Path

import canada_trq_tracker as t

# --- Judgement thresholds (not official rules) ------------------------------
# Within 0.1 percentage point of its cap, a country counts as "at the cap".
AT_CAP_TOLERANCE = 0.001
# Countries still under their cap adding less than 0.5 pp of the quota per
# week (together) count as "not moving".
FLAT_PACE_PER_WEEK = 0.005
# Pace is measured over the last 14 days, and needs at least 7.
PACE_WINDOW_DAYS = 14
MIN_WINDOW_DAYS = 7
# A share falling by more than 0.01 pp means permits were cancelled/amended.
DROP_TOLERANCE = 0.0001
# Officially not zero, but under 0.1% of the quota left: "almost used up"
# rather than a run-out date of tomorrow.
ALMOST_USED_UP_SHARE = 0.001

# --- Statuses ----------------------------------------------------------------
USED_UP = "used_up"
ALMOST_USED_UP = "almost_used_up"
HELD_AT_CAP = "held_at_cap"
RUN_OUT = "run_out"
MAY_NOT_FILL = "may_not_fill"
NO_RECENT_USE = "no_recent_use"
NOT_ENOUGH_DATA = "not_enough_data"

GROUPS = ("NFTA", "FTA")


@dataclass
class Observation:
    day: date
    shares: dict[str, float]               # country -> share of the quarter's quota (0..1)
    official_used: float | None = None     # Part A "Current utilization (%)"
    remaining_kgm: float | None = None     # Part A "Remaining quota (KGM)"

    @property
    def used(self) -> float:
        if self.official_used is not None:
            return self.official_used
        return sum(self.shares.values())


@dataclass
class QuotaSeries:
    group: str                 # "NFTA" or "FTA"
    product: str
    quarter_start: date
    quarter_end: date
    max_quota_kgm: float
    max_share: float           # per-country cap, 0..1
    observations: list[Observation] = field(default_factory=list)
    item_number: int | None = None


@dataclass
class Estimate:
    status: str
    as_of: date
    used: float
    remaining_kgm: float
    capped: list[str]
    cancelled: list[str] = field(default_factory=list)
    window: tuple[date, date] | None = None
    growing: dict[str, float] = field(default_factory=dict)   # country -> pp of quota per week
    run_out: date | None = None
    projected_end: float | None = None
    ceiling: float | None = None   # where use stops if every growing country reaches its cap


def _pick_base(obs: list[Observation], last_day: date) -> Observation | None:
    """The observation the pace is measured from: the latest one at least
    PACE_WINDOW_DAYS back, else the earliest one at least MIN_WINDOW_DAYS back."""
    window = [o for o in obs if (last_day - o.day).days >= PACE_WINDOW_DAYS]
    if window:
        return window[-1]
    usable = [o for o in obs if (last_day - o.day).days >= MIN_WINDOW_DAYS]
    return usable[0] if usable else None


def estimate(s: QuotaSeries, as_of: date | None = None) -> Estimate:
    obs = sorted((o for o in s.observations if as_of is None or o.day <= as_of), key=lambda o: o.day)
    if not obs:
        raise ValueError(f"no observations for {s.group} {s.product} up to {as_of}")
    last = obs[-1]
    cap = s.max_share
    used = last.used
    capped = sorted(c for c, v in last.shares.items() if cap and v >= cap - AT_CAP_TOLERANCE)
    remaining = (last.remaining_kgm if last.remaining_kgm is not None
                 else max(0.0, 1.0 - used) * s.max_quota_kgm)
    base_kw = dict(as_of=last.day, used=used, remaining_kgm=remaining, capped=capped)

    officially_empty = last.remaining_kgm is not None and last.remaining_kgm <= 0
    if officially_empty or (last.remaining_kgm is None and used >= 0.9999):
        return Estimate(USED_UP, **base_kw)
    if s.max_quota_kgm and remaining <= ALMOST_USED_UP_SHARE * s.max_quota_kgm:
        return Estimate(ALMOST_USED_UP, **base_kw)

    base = _pick_base(obs, last.day)
    if base is None:
        return Estimate(NOT_ENOUGH_DATA, **base_kw)

    span = (last.day - base.day).days
    countries = set(last.shares) | set(base.shares)
    change = {c: last.shares.get(c, 0.0) - base.shares.get(c, 0.0) for c in countries}
    cancelled = sorted(c for c, d in change.items() if d < -DROP_TOLERANCE)
    per_day = {c: d / span for c, d in change.items() if d > 0 and c not in capped}
    kw = dict(base_kw, cancelled=cancelled, window=(base.day, last.day),
              growing={c: p * 7 for c, p in per_day.items()})

    if sum(per_day.values()) * 7 < FLAT_PACE_PER_WEEK:
        return Estimate(HELD_AT_CAP if capped else NO_RECENT_USE, **kw)

    # Each growing country keeps its own pace until it reaches its own cap (§3.4).
    headroom = {c: max(0.0, cap - last.shares.get(c, 0.0)) for c in per_day}
    ceiling = min(1.0, used + sum(headroom.values()))
    horizon = (s.quarter_end - last.day).days
    gain = 0.0
    for d in range(1, horizon + 1):
        gain = sum(min(headroom[c], p * d) for c, p in per_day.items())
        if used + gain >= 1.0 - 1e-9:
            return Estimate(RUN_OUT, run_out=last.day + timedelta(days=d), ceiling=ceiling, **kw)
    return Estimate(MAY_NOT_FILL, projected_end=min(1.0, used + gain), ceiling=ceiling, **kw)


# --- Official CSV -------------------------------------------------------------

class _EveryProduct:
    """Stands in for TRACKED_PRODUCTS so parse_trq_csv keeps all 23 classes."""
    def __contains__(self, item):
        return True

    def __iter__(self):
        return iter(())


@contextmanager
def _all_products():
    saved = t.TRACKED_PRODUCTS
    t.TRACKED_PRODUCTS = _EveryProduct()
    try:
        yield
    finally:
        t.TRACKED_PRODUCTS = saved


def read_official_csv(csv_text: str) -> dict[str, dict]:
    """All 23 product classes from one official CSV, with Part A's own
    Remaining quota (KGM), which parse_trq_csv does not return.

    Reuses the tracker's parser (and its fail-loud structure checks) for the
    per-country shares, so both readers agree on the format."""
    with _all_products():
        parsed = t.parse_trq_csv(csv_text)
    rows = list(csv.reader(io.StringIO(csv_text)))
    first = ",".join(rows[0])
    offset = 6 if first.startswith("Textbox") else 0
    remaining: dict[int, float] = {}
    i = 4  # Part A starts on record 5 in both formats (tracker's _PART_A_START)
    while i < len(rows) and ",".join(rows[i]).strip():
        f = rows[i]
        if len(f) >= offset + 7:
            remaining[int(f[offset])] = t.parse_number(f[offset + 6])
        i += 1
    out = {}
    for name, d in parsed.items():
        out[name] = {
            "item_number": d["item_number"],
            "max_quota_kgm": float(d["max_quota"]),
            "max_share": d["max_share"],
            "used": d["total_util_pct"],
            "remaining_kgm": remaining.get(d["item_number"]),
            "shares": dict(d["countries"]),
        }
    return out


def observations_from_snapshots(root: Path) -> dict[tuple[str, date, str], QuotaSeries]:
    """Series from the daily snapshot folders written by tools/daily_snapshot.py.

    An observation is dated by the file's HTTP Last-Modified (the data date),
    not by the download date; identical files on later days collapse into one."""
    series: dict[tuple[str, date, str], QuotaSeries] = {}
    seen: set[tuple[str, date, str]] = set()  # (group, start, sha256)
    for meta_path in sorted(Path(root).glob("*/meta.json")):
        folder = meta_path.parent
        for run in json.loads(meta_path.read_text(encoding="utf-8")):
            for r in run.get("reports", []):
                if not r.get("parse_ok"):
                    continue
                group, start = r["partner"], date.fromisoformat(r["start"])
                if (group, start, r["sha256"]) in seen:
                    continue
                seen.add((group, start, r["sha256"]))
                day = (parsedate_to_datetime(r["last_modified"]).date() if r.get("last_modified")
                       else date.fromisoformat(folder.name))
                text = (folder / r["file"]).read_bytes().decode("utf-8", errors="replace")
                for product, d in read_official_csv(text).items():
                    key = (group, start, product)
                    s = series.setdefault(key, QuotaSeries(
                        group=group, product=product, quarter_start=start,
                        quarter_end=date.fromisoformat(r["end"]),
                        max_quota_kgm=d["max_quota_kgm"], max_share=d["max_share"],
                        item_number=d["item_number"]))
                    s.observations.append(Observation(day, d["shares"], d["used"], d["remaining_kgm"]))
    for s in series.values():
        s.observations.sort(key=lambda o: o.day)
    return series


# --- Weekly workbook history --------------------------------------------------

_SHEET_RE = re.compile(r"^(non-FTA|FTA) Q\d$")
_TITLE_DATES_RE = re.compile(r"([A-Z][a-z]+ \d{1,2}, \d{4}) to ([A-Z][a-z]+ \d{1,2}, \d{4})")


def series_from_workbook(path: Path) -> dict[tuple[str, date, str], QuotaSeries]:
    """Weekly history of the 8 tracked products from the published workbook.

    Dates are the download dates in the header row, not data dates. A date
    column with no non-zero value anywhere on its sheet is skipped: that is a
    bring-up artefact (the blank 2 Aug 2026 column), not a real reading.
    Elsewhere a blank cell means the country had not used any quota yet."""
    import openpyxl  # local import: only this loader needs it

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out: dict[tuple[str, date, str], QuotaSeries] = {}
    for ws in wb.worksheets:
        m = _SHEET_RE.match(ws.title)
        if not m:
            continue
        group = "NFTA" if m.group(1) == "non-FTA" else "FTA"
        rows = list(ws.iter_rows(values_only=True))
        title = re.search(_TITLE_DATES_RE, str(rows[0][0] or ""))
        if not title:
            raise ValueError(f"sheet {ws.title!r}: no quarter dates in title {rows[0][0]!r}")
        q_start, q_end = (datetime.strptime(x, "%B %d, %Y").date() for x in title.groups())

        date_cols: list[tuple[int, date]] = []
        for col, v in enumerate(rows[1]):
            if col < 4 or v is None:
                continue
            if str(v).strip().upper() == "OVER":
                break
            date_cols.append((col, datetime.strptime(str(v).strip(), "%B %d %Y").date()))

        def num(r, c):
            v = r[c] if c < len(r) else None
            return float(v) if isinstance(v, (int, float)) else None

        data_rows = [r for r in rows[2:] if r[1] and str(r[1]).strip() != "TOTAL"]
        live = [(c, d) for c, d in date_cols if any(num(r, c) for r in data_rows)]

        product = None
        by_product: dict[str, list[tuple]] = {}
        for r in rows[2:]:
            if r[0] and str(r[0]).strip():
                product = str(r[0]).strip()
            if product and r[1] and str(r[1]).strip() != "TOTAL":
                by_product.setdefault(product, []).append(r)

        for product, prows in by_product.items():
            s = QuotaSeries(group=group, product=product, quarter_start=q_start, quarter_end=q_end,
                            max_quota_kgm=float(prows[0][2] or 0), max_share=float(prows[0][3] or 0))
            for c, d in live:
                shares = {str(r[1]).strip(): num(r, c) or 0.0 for r in prows}
                s.observations.append(Observation(d, shares))
            out[(group, q_start, product)] = s
    wb.close()
    return out


def official_quarter_dates(landing_html: str) -> dict[tuple[str, date], date]:
    """(group, quarter start) -> quarter end, as the official landing page
    lists them. The workbook titles can be a day off (Y1Q4 says 26 Jun; the
    page now says 27 Jun), and the projection horizon should be official."""
    from bs4 import BeautifulSoup

    out: dict[tuple[str, date], date] = {}
    for a in BeautifulSoup(landing_html, "lxml").find_all("a", href=True):
        base = a["href"].rsplit("/", 1)[-1].upper()
        if not base.startswith("TRQ_"):
            continue
        parsed = t._parse_quarter_label(a.get_text(" ", strip=True))
        if parsed:
            out[("NFTA" if "NFTA" in base else "FTA", parsed[1])] = parsed[2]
    return out


def merge(*sources: dict[tuple[str, date, str], QuotaSeries]) -> dict[tuple[str, date, str], QuotaSeries]:
    """Combine series by (group, quarter start, product). Later sources win on
    the same day, so pass the official snapshots last."""
    merged: dict[tuple[str, date, str], QuotaSeries] = {}
    for src in sources:
        for key, s in src.items():
            if key not in merged:
                merged[key] = QuotaSeries(**{**s.__dict__, "observations": list(s.observations)})
                continue
            m = merged[key]
            by_day = {o.day: o for o in m.observations}
            by_day.update({o.day: o for o in s.observations})
            m.observations = sorted(by_day.values(), key=lambda o: o.day)
            m.item_number = s.item_number or m.item_number
            m.quarter_end = s.quarter_end  # the official source's dates win
    return merged
