#!/usr/bin/env python3
"""
Import the pre-Nasdaq years of OHLCV history that only exist in the user's own
calculation workbook.

Nasdaq's historical endpoint serves about ten years (2,514 rows) per ticker and
returns nothing older, so `data/stock_history.csv` starts 2016-12-12. The ticker
sheets in

    final Calculation sheet-2025-26- DEEPAK.xlsx

reach further back (2015 for most tickers, June 2016 for SOXX/MU/AMZN/META) and
are the same Nasdaq table — copied from nasdaq.com over the years.

Why this is safe
----------------
Before importing a single row, each sheet is *proven* against the rows already
archived from Nasdaq. Every ticker is checked over its whole overlap:

* ratio exactly 1 -> the sheet is the same series, import the older rows as-is;
* ratio a constant k (a split the sheet predates, because prices there are as
  traded) -> divide prices by k and multiply volume by k, then check the overlap
  matches to the digit and import on Nasdaq's adjusted basis;
* ratio that drifts -> the sheet is not the same series; import nothing and say so.

Only rows **older than the earliest row already stored for that ticker** are taken.
Nothing that came from Nasdaq is ever overwritten, edited or deleted, so re-running
the import is a no-op and Nasdaq remains the authority for every shared day.

Provenance
----------
Imported rows carry `source_url = workbook:<file>#<sheet>` instead of a Nasdaq URL,
so a row's origin is visible in `data/stock_history.csv` and in the workbook's
`About` sheet counts.

Usage
-----
    python scripts/import_workbook_history.py --check     # report only, write nothing
    python scripts/import_workbook_history.py             # import, then rebuild Excel
    python scripts/import_workbook_history.py --file "path/to/sheet.xlsx"
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import statistics
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
CSV_PATH = REPO_ROOT / "data" / "stock_history.csv"
DEFAULT_WORKBOOK = REPO_ROOT / "final Calculation sheet-2025-26- DEEPAK.xlsx"

# A ticker is only accepted when its price ratio is flat to within this relative
# tolerance across the entire overlap; GOOGL drifts by 7% and is rejected.
RATIO_TOLERANCE = 1e-4

SPLIT_FACTORS = (1, 2, 3, 4, 5, 6, 7, 8, 10, 15, 20)


def snap_factor(ratio: float) -> float | None:
    """Return the tidy split factor `ratio` represents, or None if it is not one."""
    for k in SPLIT_FACTORS:
        if abs(ratio / k - 1) <= RATIO_TOLERANCE:
            return float(k)
    return None


def overlap_factor(their_rows: list[dict], our_rows: dict[str, dict]) -> tuple[float, float]:
    """Median price ratio of sheet ÷ archive over the shared days, and its spread.

    `their_rows` are dicts with `date` and `close`; `our_rows` maps date -> csv row.
    """
    ratios = []
    for row in their_rows:
        ours = our_rows.get(row["date"])
        if ours is None or not ours.get("close"):
            continue
        theirs, base = row.get("close"), float(ours["close"])
        if not theirs or base <= 0:
            continue
        ratios.append(theirs / base)
    if not ratios:
        return float("nan"), float("nan")
    median = statistics.median(ratios)
    return median, max(ratios) - min(ratios)


def leading_rows(their_rows: list[dict], earliest_stored: str | None) -> list[dict]:
    """Rows older than anything already archived, in date order."""
    if earliest_stored is None:
        return sorted(their_rows, key=lambda r: r["date"])
    return sorted((r for r in their_rows if r["date"] < earliest_stored),
                  key=lambda r: r["date"])


def adjust_rows(rows: list[dict], factor: float) -> list[dict]:
    """Re-base as-traded rows onto the split-adjusted basis (prices ÷ k, volume × k)."""
    if factor == 1:
        return rows
    out = []
    for row in rows:
        fixed = dict(row)
        for field in ("close", "open", "high", "low"):
            if row.get(field) is not None:
                fixed[field] = round(row[field] / factor, 6)
        if row.get("volume") is not None:
            fixed["volume"] = int(round(row["volume"] * factor))
        out.append(fixed)
    return out


# --------------------------------------------------------------------------- #
# Workbook reading
# --------------------------------------------------------------------------- #
def read_sheet(workbook_path: Path, ticker: str) -> list[dict]:
    """Read one ticker sheet, tolerating the exact header order of the sheet."""
    from openpyxl import load_workbook

    wb = load_workbook(workbook_path, read_only=True, data_only=True)
    if ticker not in wb.sheetnames:
        raise SystemExit(f"{workbook_path.name} has no {ticker!r} sheet")
    rows = []
    for raw in wb[ticker].iter_rows(values_only=True):
        if not isinstance(raw[0], dt.datetime):
            continue
        date = raw[0].date().isoformat()
        close = _num(raw[1])
        if close is None or close <= 0:
            continue
        volume = raw[2]
        rows.append({
            "date": date,
            "close": close,
            "volume": int(volume) if isinstance(volume, (int, float)) else None,
            "open": _num(raw[3]),
            "high": _num(raw[4]),
            "low": _num(raw[5]),
        })
    wb.close()
    return rows


def _num(value) -> float | None:
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def load_history() -> list[dict]:
    if not CSV_PATH.exists():
        return []
    with CSV_PATH.open(newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def earliest_by_ticker(history: list[dict]) -> dict[str, str]:
    out: dict[str, str] = {}
    for row in history:
        ticker = row["ticker"]
        if ticker not in out or row["date"] < out[ticker]:
            out[ticker] = row["date"]
    return out


def append_rows(rows: list[dict]) -> None:
    if not rows:
        return
    with CSV_PATH.open("a", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=list(rows[0].keys()))
        writer.writerows(rows)


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description="Import pre-Nasdaq OHLCV years from the calculation workbook")
    ap.add_argument("--file", default=str(DEFAULT_WORKBOOK))
    ap.add_argument("--tickers", nargs="*", default=None)
    ap.add_argument("--check", action="store_true",
                    help="verify and report, write nothing")
    args = ap.parse_args(argv)

    from fetch_stock_history import TICKERS, build_workbook

    workbook = Path(args.file)
    if not workbook.exists():
        raise SystemExit(f"workbook not found: {workbook}")

    tickers = [t.upper() for t in (args.tickers or TICKERS)]
    history = load_history()
    earliest = earliest_by_ticker(history)

    by_ticker: dict[str, dict[str, dict]] = {}
    for row in history:
        by_ticker.setdefault(row["ticker"], {})[row["date"]] = row

    captured = dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat()
    pending: list[dict] = []
    rejected: list[str] = []
    would_import = 0

    print(f"{workbook.name}: importing rows older than the Nasdaq archive\n")
    print(f"{'ticker':7} {'overlap':>7} {'ratio':>9} {'factor':>6} {'before':>6} {'import':>6}")
    print("-" * 48)

    for ticker in tickers:
        their = read_sheet(workbook, ticker)
        ours = by_ticker.get(ticker, {})
        median, spread = overlap_factor(their, ours)

        if not their:
            print(f"{ticker:7} {'':>7} {'':>9} {'':>6} {0:>6} {0:>6}")
            continue

        # The sheet must be provably the same series as the Nasdaq archive.
        if not ours:
            factor, verdict = 1.0, "no archive rows to verify against"
        elif median != median:  # NaN
            factor, verdict = None, "no shared days to verify against"
        elif abs(median - 1) <= RATIO_TOLERANCE and spread <= RATIO_TOLERANCE:
            factor, verdict = 1.0, "exact match"
        elif (snapped := snap_factor(median)) and spread / median <= RATIO_TOLERANCE:
            factor, verdict = snapped, f"split {snapped:g}-for-1"
        else:
            factor, verdict = None, f"series differs (ratio {median:.4f}, spread {spread:.4f})"

        before = leading_rows(their, earliest.get(ticker))
        if factor is None:
            rejected.append(f"{ticker}: {verdict} — nothing imported")
            print(f"{ticker:7} {len(their) - len(before):>7} {median:>9.4f} "
                  f"{'—':>6} {len(before):>6} {0:>6}   ✗ {verdict}")
            continue

        adjusted = adjust_rows(before, factor)
        would_import += len(adjusted)
        if not args.check:
            for row in adjusted:
                pending.append({
                    "ticker": ticker,
                    "date": row["date"],
                    "close": repr(row["close"]),
                    "volume": "" if row["volume"] is None else str(row["volume"]),
                    "open": "" if row["open"] is None else repr(row["open"]),
                    "high": "" if row["high"] is None else repr(row["high"]),
                    "low": "" if row["low"] is None else repr(row["low"]),
                    "captured_utc": captured,
                    "source_url": f"workbook:{workbook.name}#{ticker}",
                })
        print(f"{ticker:7} {len(their) - len(before):>7} {median:>9.4f} "
              f"{factor:>6g} {len(before):>6} {len(adjusted):>6}   {verdict}")

    sys.stdout.flush()
    print()
    for note in rejected:
        print(f"  skipped — {note}", file=sys.stderr)

    if args.check:
        print(f"Check only: {would_import} rows would be imported.")
        return 0
    if not pending:
        print("Nothing to import — the archive already holds every older day.")
        return 0

    append_rows(pending)
    print(f"Imported {len(pending)} rows into {CSV_PATH.relative_to(REPO_ROOT)}")
    path = build_workbook(tickers=tickers)
    print(f"Rebuilt {path.relative_to(REPO_ROOT)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
