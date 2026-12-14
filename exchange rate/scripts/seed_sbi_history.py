#!/usr/bin/env python3
"""
Seed the SBI TT-rate history from the `exchangerate` sheet of the calculation workbook.

Why this exists
---------------
SBI publishes exactly **one** FOREX_CARD_RATES PDF and overwrites it every business
day; there is no archive endpoint. So the daily fetcher can only ever capture
*today's* card — any day it missed is gone from the source for good. The history in

    final Calculation sheet-2025-26- DEEPAK.xlsx  ->  sheet "exchangerate"

is the only surviving record of those past cards, and this script puts it into
`data/sbi_forex_card_rates.csv` so the per-currency workbooks carry one continuous
series instead of a single day.

What it does
------------
* Reads the workbook's own column order:

      DATE | TT BUY | TT SELL | BILL BUY | BILL SELL
           | FOREX TRAVEL CARD BUY | FOREX TRAVEL CARD SELL | CN BUY | CN SELL

  That is the same nine columns as `data/SBI-TT-rate/USD.xlsx` once
  `CARD TIME` (a sheet convention, not SBI data) is factored out.
* Takes only days **older than the earliest row the feed already holds**, so a
  genuine capture from SBI's own PDF always wins over a transcription and re-running
  is a no-op.
* Writes USD rows with `unit = 1` and `source_url = workbook:<file>#exchangerate`,
  keeping provenance visible. Missing cells are written as empty, never as zero.

For the years where the sheet holds TT BUY only, the other seven columns are blank —
that is what the sheet contains, and blanks are preserved rather than invented.

Usage
-----
    python scripts/seed_sbi_history.py --check    # report only, write nothing
    python scripts/seed_sbi_history.py            # seed, then rebuild the workbooks
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
CSV_PATH = REPO_ROOT / "data" / "sbi_forex_card_rates.csv"
DEFAULT_WORKBOOK = REPO_ROOT / "final Calculation sheet-2025-26- DEEPAK.xlsx"
SHEET = "exchangerate"
CURRENCY = "USD"

# Sheet columns 1..8 map onto these CSV fields, in order.
SHEET_TO_FIELDS = ["tt_buy", "tt_sell", "bill_buy", "bill_sell",
                   "card_buy", "card_sell", "cn_buy", "cn_sell"]


def _value(raw) -> str | None:
    """Normalise a sheet cell to a rate string, or None when the sheet is blank."""
    if raw is None:
        return None
    if isinstance(raw, str):
        raw = raw.strip()
        if not raw:
            return None
    try:
        number = float(raw)
    except (TypeError, ValueError):
        return None
    if number == 0:
        # A zero means "SBI did not quote this column", which is what a blank
        # already says; storing 0 would read as a real rate of zero.
        return None
    return repr(number)


def read_history(workbook_path: Path) -> list[dict]:
    """Read every dated row of the exchangerate sheet in SBI's column order."""
    from openpyxl import load_workbook

    wb = load_workbook(workbook_path, read_only=True, data_only=True)
    if SHEET not in wb.sheetnames:
        raise SystemExit(f"{workbook_path.name} has no {SHEET!r} sheet")

    rows: list[dict] = []
    for raw in wb[SHEET].iter_rows(min_row=2, values_only=True):
        if not isinstance(raw[0], dt.datetime):
            continue
        stamp = raw[0]
        rates = [_value(raw[i]) for i in range(1, 9)]
        if all(v is None for v in rates):
            continue
        row = {
            "card_date": stamp.date().isoformat(),
            "card_time": f"{stamp.hour:02d}:{stamp.minute:02d}",
            "currency": CURRENCY,
            "unit": 1,
        }
        row.update(dict(zip(SHEET_TO_FIELDS, rates)))
        rows.append(row)
    wb.close()
    rows.sort(key=lambda r: (r["card_date"], r["card_time"]))
    return rows


def load_csv() -> list[dict]:
    if not CSV_PATH.exists():
        return []
    with CSV_PATH.open(newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def earliest(rows: list[dict], currency: str) -> str | None:
    dates = [r["card_date"] for r in rows if r["currency"] == currency]
    return min(dates) if dates else None


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description="Seed SBI TT history from the calculation workbook")
    ap.add_argument("--file", default=str(DEFAULT_WORKBOOK))
    ap.add_argument("--check", action="store_true", help="report only, write nothing")
    args = ap.parse_args(argv)

    from fetch_sbi_tt_rate import CSV_COLUMNS, build_workbooks

    workbook = Path(args.file)
    if not workbook.exists():
        raise SystemExit(f"workbook not found: {workbook}")

    sheet_rows = read_history(workbook)
    if not sheet_rows:
        raise SystemExit(f"no dated rows found in {workbook.name}#{SHEET}")

    stored = load_csv()
    seen = {(r["card_date"], r["card_time"], r["currency"]) for r in stored}
    floor = earliest(stored, CURRENCY)

    taken, skipped_newer = [], 0
    for row in sheet_rows:
        if floor is not None and row["card_date"] >= floor:
            skipped_newer += 1
            continue
        if (row["card_date"], row["card_time"], row["currency"]) in seen:
            continue
        taken.append(row)

    print(f"{workbook.name}#{SHEET}: {len(sheet_rows)} dated rows "
          f"({sheet_rows[0]['card_date']} .. {sheet_rows[-1]['card_date']})")
    if floor:
        print(f"feed already starts {floor}; {skipped_newer} sheet rows are on or "
              f"after that date and are left to the live captures")
    full = sum(1 for r in taken if any(r[f] for f in SHEET_TO_FIELDS[1:]))
    print(f"to import: {len(taken)} rows "
          f"({len(taken) - full} with TT BUY only, {full} with the full card)")

    if args.check:
        print("Check only: nothing written.")
        return 0
    if not taken:
        print("Nothing to import — the feed already covers these days.")
        return 0

    captured = dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat()
    out = []
    for row in taken:
        record = dict(row)
        record["captured_utc"] = captured
        record["source_url"] = f"workbook:{workbook.name}#{SHEET}"
        out.append({field: ("" if record.get(field) is None else record[field])
                    for field in CSV_COLUMNS})

    # Keep the file chronological: re-read, merge, sort, rewrite.
    merged = stored + out
    merged.sort(key=lambda r: (r["card_date"], r["card_time"], r["currency"]))
    with CSV_PATH.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=CSV_COLUMNS)
        writer.writeheader()
        writer.writerows(merged)

    print(f"Imported {len(out)} rows -> {CSV_PATH.relative_to(REPO_ROOT)} "
          f"({len(merged)} rows total)")
    written = build_workbooks()
    print(f"Rebuilt {len(written)} workbooks")
    return 0


if __name__ == "__main__":
    sys.exit(main())
