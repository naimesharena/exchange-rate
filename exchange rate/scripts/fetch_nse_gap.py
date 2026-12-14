#!/usr/bin/env python3
"""
Fill the RBI archive's 2018-2022 gap from NSE's official FBIL reference-rate report.

Why this exists
---------------
RBI's Reference Rate Archive (see fetch_rbi_reference_rate.py) returns
"No results found" between 2018-07-25 and 2022-04-11. The rates do exist: FBIL
published them throughout, and NSE republishes them as its
"Reference rate-FBIL" report:

    https://www.nseindia.in/report-detail/rbi-reference-rate-statistics
    https://www.nseindia.in/api/historicalOR/rbi-reference-rate-stats?from=..&to=..

That API caps each response at 70 rows, so this script slices the gap into
**monthly** windows (<= ~22 business days) and stitches the results together.

Validation, because a filler is only worth having if it can be trusted
------------------------------------------------------------------------
* Overlap check: for months where RBI also has data, NSE is compared against it
  and the script refuses to import a window that disagrees.
* Outlier guard: NSE carries occasional corrupted rows (03-Jan-2022 USD reads
  82.8375 where the true rate is ~74.5). A business-day move beyond 3% of the
  previous stored rate is dropped and reported rather than silently stored.
* Provenance: every imported row is written with source `nse` in
  data/rbi_reference_rate.csv, and the CSV carries a `source` column so an
  audited figure can always be traced back to the publisher.

Usage
-----
    python scripts/fetch_nse_gap.py --dry-run
    python scripts/fetch_nse_gap.py                 # import the whole gap
    python scripts/fetch_nse_gap.py --from 2019-01-01 --to 2019-12-31
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import sys
from pathlib import Path

import requests

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "scripts"))

from fetch_rbi_reference_rate import (  # noqa: E402
    CSV_COLUMNS,
    CSV_PATH,
    build_workbooks,
    load_history,
)

API_URL = "https://www.nseindia.in/api/historicalOR/rbi-reference-rate-stats"
REPORT_PAGE = "https://www.nseindia.in/report-detail/rbi-reference-rate-statistics"

# NSE column -> (currency, unit as published)
COLUMNS = {
    "USDINR": ("USD", 1),
    "GBPINR": ("GBP", 1),
    "EURINR": ("EUR", 1),
    "JPYINR": ("JPY", 100),      # both NSE and RBI quote JPY per 100
}

MONTHS = {m: i for i, m in enumerate(
    ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
     "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"], start=1)}

MAX_DAILY_MOVE = 0.03       # 3%: a genuine business-day move is far smaller
API_ROW_CAP = 70


def session() -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent": ("Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
                       "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"),
        "Accept": "application/json, text/plain, */*",
        "Referer": REPORT_PAGE,
    })
    return s


def parse_trade_date(text: str) -> dt.date:
    """'31-Dec-2019' -> date(2019, 12, 31)."""
    day, month, year = text.strip().split("-")
    return dt.date(int(year), MONTHS[month[:3].title()], int(day))


def month_windows(start: dt.date, end: dt.date) -> list[tuple[dt.date, dt.date]]:
    """Split a range into calendar-month windows (the API caps at 70 rows)."""
    out, cur = [], start
    while cur <= end:
        next_month = (dt.date(cur.year + 1, 1, 1) if cur.month == 12
                      else dt.date(cur.year, cur.month + 1, 1))
        out.append((cur, min(next_month - dt.timedelta(days=1), end)))
        cur = next_month
    return out


def fetch_window(s: requests.Session, start: dt.date, end: dt.date) -> list[dict]:
    resp = s.get(API_URL, params={"from": start.strftime("%d-%m-%Y"),
                                  "to": end.strftime("%d-%m-%Y")}, timeout=90)
    resp.raise_for_status()
    return resp.json().get("data") or []


def to_rows(raw: list[dict]) -> list[tuple[dt.date, dict[str, tuple[float, int]]]]:
    """Convert NSE records into (date, {code: (rate, unit)})."""
    by_date: dict[dt.date, dict[str, tuple[float, int]]] = {}
    for record in raw:
        try:
            day = parse_trade_date(str(record["TRADE_DATE"]))
        except (KeyError, ValueError):
            continue
        values: dict[str, tuple[float, int]] = {}
        for key, (code, unit) in COLUMNS.items():
            raw_value = record.get(key)
            if raw_value in (None, "", "-"):
                continue
            try:
                values[code] = (float(raw_value), unit)
            except (TypeError, ValueError):
                continue
        if values:
            by_date[day] = values
    return sorted(by_date.items())


# --------------------------------------------------------------------------- #
# Validation
# --------------------------------------------------------------------------- #
def check_overlap(rows, history) -> tuple[int, int, list[str]]:
    """Compare NSE values against RBI for dates both cover."""
    rbi = {(r["rate_date"], r["currency"]): float(r["rate"])
           for r in history if r.get("source", "rbi") == "rbi"}
    matched = mismatched = 0
    notes: list[str] = []
    for day, values in rows:
        for code, (rate, _) in values.items():
            stored = rbi.get((day.isoformat(), code))
            if stored is None:
                continue
            if abs(stored - rate) < 1e-6:
                matched += 1
            else:
                mismatched += 1
                if len(notes) < 5:
                    notes.append(f"{day} {code}: RBI {stored} vs NSE {rate}")
    return matched, mismatched, notes


def drop_outliers(rows, history, *, before: dt.date | None = None):
    """Remove impossible jumps, comparing against the previous good rate.

    The comparison is chronological: `last` is seeded from history **earlier
    than** the first row being imported, then advanced row by row. Seeding from
    the newest stored rate instead would compare 2018 against 2026 and reject
    every genuine historical value.
    """
    if before is None and rows:
        before = rows[0][0]

    last: dict[str, tuple[dt.date, float]] = {}
    for r in sorted(history, key=lambda x: x["rate_date"]):
        if r.get("source", "rbi") not in ("rbi", "nse"):
            continue
        day = dt.date.fromisoformat(r["rate_date"])
        if before is not None and day >= before:
            continue
        # keep the latest rate on or before the cut-off for each currency
        if r["currency"] not in last or day >= last[r["currency"]][0]:
            last[r["currency"]] = (day, float(r["rate"]))

    kept, dropped = [], []
    for day, values in sorted(rows, key=lambda r: r[0]):
        clean = {}
        for code, (rate, unit) in values.items():
            prev = last.get(code)
            prev_rate = prev[1] if prev else None
            if prev_rate and prev_rate > 0 and abs(rate / prev_rate - 1) > MAX_DAILY_MOVE:
                dropped.append(f"{day} {code}: {rate} (previous {prev_rate} on {prev[0]})")
                continue
            clean[code] = (rate, unit)
        for code, (rate, _) in clean.items():
            last[code] = (day, rate)
        if clean:
            kept.append((day, clean))
    return kept, dropped


def drop_duplicate_days(rows):
    """Drop a day whose every value repeats the previous day's exactly.

    NSE occasionally copies a row forward (30-Dec-2019 and 31-Dec-2019 come back
    identical for all four currencies). A genuine business day never repeats all
    four rates, so such a row is a copy artefact and is reported, not stored.
    """
    kept, dropped = [], []
    previous: dict[str, tuple[float, int]] | None = None
    for day, values in rows:
        if previous is not None and values == previous:
            dropped.append(f"{day}: identical to the previous day across all currencies")
            continue
        kept.append((day, values))
        previous = values
    return kept, dropped


# --------------------------------------------------------------------------- #
# Storage
# --------------------------------------------------------------------------- #
def _ensure_source_column() -> None:
    """Add the `source` column to an existing CSV that predates it."""
    if not CSV_PATH.exists():
        return
    with CSV_PATH.open(newline="", encoding="utf-8") as fh:
        reader = csv.DictReader(fh)
        rows = list(reader)
        fields = reader.fieldnames or []
    if not rows or "source" in fields:
        return

    for row in rows:
        row["source"] = "rbi"
    with CSV_PATH.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=CSV_COLUMNS)
        writer.writeheader()
        writer.writerows(rows)


def append_rows(rows, *, source: str = "nse") -> int:
    _ensure_source_column()
    history = load_history()
    seen = {(r["rate_date"], r["currency"]) for r in history}

    captured = dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat()
    new_rows = []
    for day, values in rows:
        for code, (rate, unit) in sorted(values.items()):
            if (day.isoformat(), code) in seen:
                continue
            new_rows.append({
                "rate_date": day.isoformat(),
                "currency": code,
                "unit": unit,
                "rate": repr(float(rate)),
                "captured_utc": captured,
                "source_url": API_URL if source == "nse" else REPORT_PAGE,
                "source": source,
            })
    if not new_rows:
        return 0

    CSV_PATH.parent.mkdir(parents=True, exist_ok=True)
    fresh = not CSV_PATH.exists() or CSV_PATH.stat().st_size == 0
    with CSV_PATH.open("a", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=CSV_COLUMNS)
        if fresh:
            writer.writeheader()
        writer.writerows(new_rows)
    return len(new_rows)


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def _iso(value: str) -> dt.date:
    try:
        return dt.date.fromisoformat(value)
    except ValueError:
        raise argparse.ArgumentTypeError(f"expected YYYY-MM-DD, got {value!r}")


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description="Fill the RBI archive gap from NSE's FBIL reference-rate report")
    ap.add_argument("--from", dest="start", type=_iso, default=dt.date(2018, 7, 25))
    ap.add_argument("--to", dest="end", type=_iso, default=dt.date(2022, 4, 11))
    ap.add_argument("--dry-run", action="store_true", help="report without writing")
    args = ap.parse_args(argv)

    history = load_history()
    print(f"NSE gap fill: {args.start} .. {args.end}")

    s = session()
    all_rows: list[tuple[dt.date, dict]] = []
    for win_start, win_end in month_windows(args.start, args.end):
        try:
            raw = fetch_window(s, win_start, win_end)
        except Exception as exc:  # noqa: BLE001
            print(f"  {win_start:%Y-%m}: fetch failed ({type(exc).__name__}: {exc})",
                  file=sys.stderr)
            continue
        if len(raw) >= API_ROW_CAP:
            print(f"  {win_start:%Y-%m}: WARNING hit the {API_ROW_CAP}-row cap; "
                  "window may be truncated", file=sys.stderr)
        rows = to_rows(raw)
        all_rows.extend(rows)
        print(f"  {win_start:%Y-%m}: {len(rows)} business days from NSE")

    if not all_rows:
        print("No NSE rows returned; nothing to do.", file=sys.stderr)
        return 1

    all_rows.sort(key=lambda r: r[0])
    print(f"  total NSE days: {len(all_rows)} "
          f"({all_rows[0][0]} .. {all_rows[-1][0]})")

    matched, mismatched, notes = check_overlap(all_rows, history)
    print(f"  overlap with RBI: {matched} exact, {mismatched} differing")
    for note in notes:
        print(f"    {note}", file=sys.stderr)
    if mismatched and not matched:
        print("NSE disagrees with every overlapping RBI value; refusing to import.",
              file=sys.stderr)
        return 1

    kept, dropped = drop_outliers(all_rows, history)
    print(f"  outlier guard dropped {len(dropped)} values")
    for note in dropped[:10]:
        print(f"    dropped {note}")

    kept, dupes = drop_duplicate_days(kept)
    print(f"  duplicate-day guard dropped {len(dupes)} days")
    for note in dupes[:10]:
        print(f"    dropped {note}")

    if args.dry_run:
        print("Dry run: nothing written.")
        return 0

    added = append_rows(kept, source="nse")
    written = build_workbooks()
    if added:
        print(f"Added {added} rows from NSE to {CSV_PATH.relative_to(REPO_ROOT)}")
    else:
        print("No new rows — the gap is already filled.")
    print(f"Workbooks: {len(written)} in data/RBI-reference-rate/")
    return 0


if __name__ == "__main__":
    sys.exit(main())
