"""Daily raw snapshot of the official Canada TRQ reports.

Prototype for the run-out estimates (see runout.py). It is NOT part of the
Monday publish: it never touches the workbook, the repository or GitHub.

Each run saves, under <root>/YYYY-MM-DD/:
  landing.html               the official landing page, as served
  <official CSV filename>    each report CSV, byte for byte
  meta.json                  one entry per run: URL, HTTP Last-Modified/ETag,
                             size, SHA-256, quarter dates, parse check

Why raw bytes and not parsed numbers: if the parser is ever wrong again
(known-issues Bug 5), history can be recomputed from these files.

Why outside the repository: the Monday task's working-tree guard refuses to
publish when anything other than the workbook has changed.

Why it also looks 15 days ahead: an importer may request a permit up to 15
days before the expected entry date (Notice to Importers 1163 §4.2.2). Next
quarter's report can therefore start filling before that quarter begins, and
the run saves it as soon as the landing page lists it.

Exit code 1 only when the current quarter's CSVs could not be saved; a failed
look-ahead is recorded in meta.json and does not fail the run.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import logging
import sys
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO))
import canada_trq_tracker as t  # noqa: E402  (needs the repo on sys.path)

DEFAULT_ROOT = Path(r"C:\DataScienceProject\_data\canadaquota\snapshots")
# Notice to Importers 1163 §4.2.2: requests accepted up to 15 days before entry.
PRE_QUARTER_DAYS = 15

log = logging.getLogger("daily_snapshot")


def save_once(folder: Path, name: str, body: bytes, now: datetime) -> tuple[str, str]:
    """Write body as folder/name unless an identical file is already there.

    A second run on the same day never overwrites: a different body is kept
    alongside, with the UTC time in its name. Returns (outcome, file name).
    """
    target = folder / name
    if target.exists():
        if target.read_bytes() == body:
            return "unchanged", name
        stem, _, ext = name.rpartition(".")
        target = folder / f"{stem}.{now:%H%M%S}.{ext}"
    target.write_bytes(body)
    return "saved", target.name


def fetch(url: str, timeout) -> tuple[bytes, dict]:
    """GET url with the tracker's session (browser UA, retries). Raises on HTTP errors."""
    resp = t.SESSION.get(url, timeout=timeout)
    resp.raise_for_status()
    info = {
        "url": url,
        "status": resp.status_code,
        "last_modified": resp.headers.get("Last-Modified"),
        "etag": resp.headers.get("ETag"),
        "bytes": len(resp.content),
        "sha256": hashlib.sha256(resp.content).hexdigest(),
    }
    return resp.content, info


def snapshot_report(folder: Path, partner: str, role: str, rep: dict, now: datetime) -> dict:
    body, info = fetch(rep["csv_url"], t.CSV_TIMEOUT)
    name = rep["csv_url"].rsplit("/", 1)[-1]
    outcome, saved_as = save_once(folder, name, body, now)
    entry = {
        "partner": partner,
        "role": role,  # "current" or "next" (found by the 15-day look-ahead)
        "quarter": rep["quarter"],
        "start": rep["start_date"].isoformat(),
        "end": rep["end_date"].isoformat(),
        "file": saved_as,
        "outcome": outcome,
        **info,
    }
    # Same decoding as download_csv(), so the check matches what the Monday run sees.
    try:
        t.parse_trq_csv(body.decode("utf-8", errors="replace"))
        entry["parse_ok"] = True
    except Exception as exc:  # recorded, not raised: the raw file is already safe
        entry["parse_ok"] = False
        entry["parse_error"] = str(exc)[:300]
    return entry


def run(root: Path, today: date) -> int:
    now = datetime.now(timezone.utc)
    folder = root / today.isoformat()
    folder.mkdir(parents=True, exist_ok=True)
    record: dict = {"run_at_utc": now.isoformat(timespec="seconds"), "reports": [], "errors": []}

    try:
        body, info = fetch(t.LANDING_URL, t.HTML_TIMEOUT)
        outcome, saved_as = save_once(folder, "landing.html", body, now)
        record["landing"] = {"file": saved_as, "outcome": outcome, **info}
    except Exception as exc:
        record["errors"].append(f"landing page: {exc}")

    failed_current = False
    try:
        current = t.discover_current_reports(today)
    except Exception as exc:
        current = None
        failed_current = True
        record["errors"].append(f"discover current: {exc}")

    if current:
        for partner in ("FTA", "NFTA"):
            try:
                record["reports"].append(snapshot_report(folder, partner, "current", current[partner], now))
            except Exception as exc:
                failed_current = True
                record["errors"].append(f"{partner} current CSV: {exc}")

        try:
            ahead = t.discover_current_reports(today + timedelta(days=PRE_QUARTER_DAYS))
            for partner in ("FTA", "NFTA"):
                if ahead[partner]["start_date"] > current[partner]["start_date"]:
                    record["reports"].append(snapshot_report(folder, partner, "next", ahead[partner], now))
            record["next_quarter_listed"] = any(r["role"] == "next" for r in record["reports"])
        except Exception as exc:
            record["errors"].append(f"look-ahead: {exc}")

    meta_path = folder / "meta.json"
    runs = json.loads(meta_path.read_text(encoding="utf-8")) if meta_path.exists() else []
    runs.append(record)
    meta_path.write_text(json.dumps(runs, indent=2, ensure_ascii=False), encoding="utf-8")

    for r in record["reports"]:
        log.info("%s %s %s: %s (%s bytes, Last-Modified %s, parse_ok=%s)", r["role"], r["partner"],
                 r["quarter"], r["outcome"], r["bytes"], r["last_modified"], r.get("parse_ok"))
    for e in record["errors"]:
        log.error(e)
    return 1 if failed_current else 0


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--root", type=Path, default=DEFAULT_ROOT, help="snapshot folder (outside the repo)")
    args = ap.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
    return run(args.root, date.today())


if __name__ == "__main__":
    sys.exit(main())
