"""Run-out estimate rules (runout.py).

Synthetic series pin each rule. Where a case comes from the real data (the
non-FTA Hot-Rolled Sheet "stuck at 42%", the 31 Aug cancellations), the
numbers are the published workbook's weekly figures. The official CSV
fixture tests the readers."""
import json
import os
import shutil
from datetime import date, timedelta

import openpyxl
import pytest

import runout as r
from conftest import FIXTURES

Q_START, Q_END = date(2026, 9, 30), date(2026, 12, 29)
D = date(2026, 11, 2)


def series(points, cap=0.41, quota=1_000_000, start=Q_START, end=Q_END, remaining=None):
    """points: [(day, {country: share of quota})]; remaining = official KGM on the last point."""
    obs = [r.Observation(day, dict(shares)) for day, shares in points]
    if remaining is not None:
        obs[-1].remaining_kgm = remaining
    return r.QuotaSeries("NFTA", "Test", start, end, quota, cap, obs)


def test_official_zero_remaining_is_used_up():
    s = series([(D, {"A": 0.5})], cap=0.9, remaining=0)
    assert r.estimate(s).status == r.USED_UP


def test_a_few_tonnes_left_is_almost_used_up_not_a_run_out_date():
    # 0.03% of an 8,750,300 kg quota left (FTA Hot-Rolled Bar, 25 Nov 2026).
    s = series([(D - timedelta(days=14), {"A": 0.95}), (D, {"A": 0.9997})], cap=1.0,
               quota=8_750_300, remaining=2_625)
    e = r.estimate(s)
    assert e.status == r.ALMOST_USED_UP
    assert e.run_out is None


def test_hot_rolled_sheet_42_percent_is_held_at_taiwan_cap():
    """Laura's 'stuck at 42%': Taiwan at the 41% cap (Notice 1163 §3.4),
    China adding about 0.1 pp a week."""
    s = series([
        (date(2026, 10, 26), {"China": 0.0095, "India": 0.0019, "Taiwan": 0.1886}),
        (date(2026, 11, 2), {"China": 0.0100, "India": 0.0019, "Taiwan": 0.41}),
        (date(2026, 11, 9), {"China": 0.0115, "India": 0.0019, "Taiwan": 0.41}),
    ], quota=2_366_700)
    e = r.estimate(s)
    assert e.status == r.HELD_AT_CAP
    assert e.capped == ["Taiwan"]
    assert e.used == pytest.approx(0.4234)
    assert e.run_out is None


def test_new_country_jumping_to_its_cap_stays_held_not_run_out():
    """16 Nov: Egypt went from nothing to the 41% cap in one week. It is at
    the cap, so its jump is not a pace that can carry on."""
    s = series([
        (date(2026, 11, 2), {"China": 0.0100, "India": 0.0019, "Taiwan": 0.41}),
        (date(2026, 11, 9), {"China": 0.0115, "India": 0.0019, "Taiwan": 0.41}),
        (date(2026, 11, 16), {"China": 0.0115, "India": 0.0019, "Taiwan": 0.41, "Egypt": 0.41}),
    ], quota=2_366_700)
    e = r.estimate(s)
    assert e.status == r.HELD_AT_CAP
    assert e.capped == ["Egypt", "Taiwan"]
    assert e.remaining_kgm == pytest.approx((1 - 0.8334) * 2_366_700)


def test_steady_pace_gives_run_out_date():
    # Two countries, 5 pp a week each, 50% left: 10 pp a week -> 35 days.
    s = series([(D - timedelta(days=14), {"A": 0.15, "B": 0.15}), (D, {"A": 0.25, "B": 0.25})], cap=0.6)
    e = r.estimate(s)
    assert e.status == r.RUN_OUT
    assert e.run_out == D + timedelta(days=35)


def test_growing_country_stops_at_its_own_cap():
    # Only A is importing, and it reaches its 41% cap long before the quota fills.
    s = series([(D - timedelta(days=14), {"A": 0.10, "B": 0.02}), (D, {"A": 0.30, "B": 0.02})])
    e = r.estimate(s)
    assert e.status == r.MAY_NOT_FILL
    assert e.ceiling == pytest.approx(0.43)
    assert e.projected_end == pytest.approx(0.43)


def test_nothing_moving_and_no_cap_is_no_recent_use():
    s = series([(D - timedelta(days=14), {"A": 0.20}), (D, {"A": 0.20})])
    assert r.estimate(s).status == r.NO_RECENT_USE


def test_under_seven_days_is_not_enough_data():
    s = series([(D - timedelta(days=3), {"A": 0.20}), (D, {"A": 0.30})])
    e = r.estimate(s)
    assert e.status == r.NOT_ENOUGH_DATA
    assert e.window is None


def test_cancellations_are_flagged_and_not_counted_as_pace():
    """Real Y2Q1 figures: Taiwan fell from the 41% cap (24 Aug) to 31.92%
    (31 Aug) as permits were cancelled (Notice 1163 §4.2.8, §4.2.15)."""
    s = series([
        (date(2026, 8, 24), {"Taiwan": 0.41, "China": 0.0373, "India": 0.0003}),
        (date(2026, 8, 31), {"Taiwan": 0.3192, "China": 0.0391, "India": 0.0003}),
    ], start=date(2026, 6, 28), end=date(2026, 9, 29))
    e = r.estimate(s)
    assert e.cancelled == ["Taiwan"]
    assert "Taiwan" not in e.growing
    assert e.status == r.NO_RECENT_USE


def test_pace_window_uses_latest_point_at_least_14_days_back():
    s = series([(D - timedelta(days=21), {"A": 0.0}), (D - timedelta(days=14), {"A": 0.10}),
                (D - timedelta(days=7), {"A": 0.15}), (D, {"A": 0.20})], cap=1.0)
    e = r.estimate(s)
    assert e.window == (D - timedelta(days=14), D)
    assert e.growing["A"] == pytest.approx(0.05)  # 10 pp over 14 days


def test_as_of_ignores_later_observations():
    s = series([(D - timedelta(days=14), {"A": 0.10}), (D, {"A": 0.20}), (D + timedelta(days=7), {"A": 0.99})])
    assert r.estimate(s, as_of=D).as_of == D


def _fixture_text():
    with open(os.path.join(FIXTURES, "TRQ_FTA_Y2Q2_multiline.csv"), encoding="utf-8", newline="") as f:
        return f.read()


def test_official_csv_reader_keeps_all_23_classes_and_part_a_remaining():
    saved = r.t.TRACKED_PRODUCTS
    data = r.read_official_csv(_fixture_text())
    assert r.t.TRACKED_PRODUCTS is saved  # the Monday run's list is restored
    assert len(data) == 23
    assert data["Carbon Steel Ingots"]["remaining_kgm"] == 92_400
    assert data["Steel Billets and Blooms"]["remaining_kgm"] == 17_625_219
    assert data["Hot-Rolled Sheet"]["remaining_kgm"] == 0
    wire = data["Steel Wire"]  # Part A prints "Max Utilized" for this one
    assert wire["remaining_kgm"] == 0 and wire["used"] == 1.0


def test_snapshot_reader_dates_by_last_modified_and_collapses_repeats(tmp_path):
    for day in ("2026-10-20", "2026-10-21"):
        folder = tmp_path / day
        folder.mkdir()
        shutil.copy(os.path.join(FIXTURES, "TRQ_FTA_Y2Q2_multiline.csv"), folder / "TRQ_FTA-Y2Q2.csv")
        (folder / "meta.json").write_text(json.dumps([{"reports": [{
            "partner": "FTA", "role": "current", "quarter": "Q2",
            "start": "2026-09-30", "end": "2026-12-29", "file": "TRQ_FTA-Y2Q2.csv",
            "sha256": "same-bytes", "parse_ok": True,
            "last_modified": "Mon, 19 Oct 2026 10:21:51 GMT"}]}]), encoding="utf-8")
    found = r.observations_from_snapshots(tmp_path)
    assert len(found) == 23
    s = found[("FTA", Q_START, "Hot-Rolled Sheet")]
    assert [o.day for o in s.observations] == [date(2026, 10, 19)]
    assert s.observations[0].remaining_kgm == 0
    assert r.estimate(s).status == r.USED_UP


def _tiny_workbook(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "non-FTA Q1"
    ws["A1"] = "Non-FTA Quota - Quarter 1: June 28, 2026 to September 29, 2026"
    ws.append([None, "Country", "Max Quota (KG)", "Max Share (%)",
               "July 27 2026", "August 2 2026", "August 3 2026", "OVER"])
    ws.append(["Hot-Rolled Sheet", "Taiwan", 2366700, 0.41, 0.41, None, 0.41])
    ws.append(["Hot-Rolled Sheet", "China", 2366700, 0.41, 0.0301, None, 0.0333])
    ws.append(["Hot-Rolled Sheet", "India", 2366700, 0.41, None, None, 0.0003])
    ws.append([None, "TOTAL", None, None, "=SUM(E3:E5)", "=SUM(F3:F5)", "=SUM(G3:G5)"])
    wb.save(path)


def test_workbook_reader_skips_the_blank_bring_up_column(tmp_path):
    path = tmp_path / "wb.xlsx"
    _tiny_workbook(path)
    s = r.series_from_workbook(path)[("NFTA", date(2026, 6, 28), "Hot-Rolled Sheet")]
    assert [o.day for o in s.observations] == [date(2026, 7, 27), date(2026, 8, 3)]
    assert s.observations[0].shares["India"] == 0.0  # blank before a country appears = 0
    assert "TOTAL" not in s.observations[0].shares
    assert (s.max_quota_kgm, s.max_share, s.quarter_end) == (2366700, 0.41, date(2026, 9, 29))


def test_merge_prefers_the_later_source_on_the_same_day():
    weekly = {("NFTA", Q_START, "Test"): series([(D, {"A": 0.20})])}
    official = series([(D, {"A": 0.21})], remaining=5)
    official.quarter_end = date(2026, 12, 30)
    merged = r.merge(weekly, {("NFTA", Q_START, "Test"): official})[("NFTA", Q_START, "Test")]
    assert [o.shares["A"] for o in merged.observations] == [0.21]
    assert merged.quarter_end == date(2026, 12, 30)
