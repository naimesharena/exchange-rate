#!/usr/bin/env python3
"""
Merge a folder of per-currency SBI reference-rate CSVs into the SBI TT feed.

The upload format is one file per currency:

    SBI_REFERENCE_RATES_USD.csv
    DATE,TT BUY,TT SELL,BILL BUY,BILL SELL,FOREX TRAVEL CARD BUY,FOREX TRAVEL CARD SELL,CN BUY,CN SELL
    04/01/2020 9.00,0,0,71.29,72.34,70.7,72.55,70.4,72.7

which is the same nine columns as the `exchangerate` sheet, with the date as
DD/MM/YYYY H.MM and unquoted columns printed as 0.

What it does
------------
* Parses those 30 files straight into `data/sbi_forex_card_rates.csv`, so the
  existing per-currency workbooks gain every day the folder holds.
* Keeps **every row already stored** and only adds `(date, time, currency)` keys
  that are missing, so SBI's own live captures always win and a re-run is a no-op.
* Treats a printed `0` as *not quoted* (blank), never as a rate of zero — the same
  rule the rest of the feed uses.
* Tags imported rows `source_url=upload:<folder>/<file>`.

Before importing, run `--verify` (implied by `--check`) to compare the folder with
what is already stored: every shared `(date, time, currency)` must agree on all
eight rates, or the import is refused.

Usage
-----
    python scripts/import_sbi_folder.py --dir "data/sbi-fx csv_files" --check
    python scripts/import_sbi_folder.py --dir "data/sbi-fx csv_files"
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import glob
import os
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
CSV_PATH = REPO_ROOT / "data" / "sbi_forex_card_rates.csv"

FILE_PREFIX = "SBI_REFERENCE_RATES_"
UPLOAD_COLUMNS = ["DATE", "TT BUY", "TT SELL", "BILL BUY", "BILL SELL",
                  "FOREX TRAVEL CARD BUY", "FOREX TRAVEL CARD SELL", "CN BUY", "CN SELL"]
FIELDS = ["tt_buy", "tt_sell", "bill_buy", "bill_sell",
          "card_buy", "card_sell", "cn_buy", "cn_sell"]

# SBI quotes these in terms of 100 foreign-currency units.
HUNDRED_UNIT = {"JPY", "THB", "KRW"}


class ImportError_(SystemExit):
    pass


def parse_stamp(stamp: str) -> tuple[dt.date, str]:
    """`04/01/2020 9.00` -> (date(2020, 1, 4), "09:00"). H.MM, not decimal hours."""
    text = (stamp or "").strip()
    if not text:
        raise ValueError("blank date")
    day_part, _, time_part = text.partition(" ")
    d, m, y = (int(x) for x in day_part.split("/"))
    if not time_part:
        return dt.date(y, m, d), "00:00"
    h, _, minute = time_part.partition(".")
    return dt.date(y, m, d), f"{int(h):02d}:{int(minute or 0):02d}"


def normalise(raw: str) -> float | None:
    """A rate as a number, or None when the publisher left it unquoted (0/blank)."""
    try:
        number = float(raw)
    except (TypeError, ValueError):
        return None
    return None if number == 0 else number


def currency_of(path: str) -> str:
    return os.path.basename(path).replace(FILE_PREFIX, "").replace(".csv", "").upper()


def read_folder(folder: Path) -> list[dict]:
    """Read every per-currency file in the folder into CSV-shaped rows."""
    files = sorted(glob.glob(str(folder / f"{FILE_PREFIX}*.csv")))
    if not files:
        raise ImportError_(f"no {FILE_PREFIX}*.csv files under {folder}")

    rows: list[dict] = []
    for path in files:
        code = currency_of(path)
        with open(path, newline="", encoding="utf-8-sig") as fh:
            reader = csv.DictReader(fh)
            missing = [c for c in UPLOAD_COLUMNS if c not in (reader.fieldnames or [])]
            if missing:
                raise ImportError_(f"{os.path.basename(path)}: missing columns {missing}")
            for raw in reader:
                try:
                    date, time = parse_stamp(raw["DATE"])
                except (ValueError, TypeError):
                    continue
                record = {
                    "card_date": date.isoformat(),
                    "card_time": time,
                    "currency": code,
                    "unit": 100 if code in HUNDRED_UNIT else 1,
                }
                for column, field in zip(UPLOAD_COLUMNS[1:], FIELDS):
                    value = normalise(raw.get(column, ""))
                    record[field] = "" if value is None else repr(value)
                record["_source"] = os.path.basename(path)
                rows.append(record)
    return rows


def load_csv() -> list[dict]:
    if not CSV_PATH.exists():
        return []
    with CSV_PATH.open(newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def verify(folder_rows: list[dict], stored: list[dict]) -> tuple[int, int, list[str]]:
    """Every shared (date, time, currency) must agree on all eight rates."""
    have = {(r["card_date"], r["card_time"], r["currency"]): r for r in stored}
    checked = agreed = 0
    problems: list[str] = []
    for row in folder_rows:
        key = (row["card_date"], row["card_time"], row["currency"])
        ours = have.get(key)
        if ours is None:
            continue
        checked += 1
        diffs = [f for f in FIELDS if normalise(row[f]) != normalise(ours.get(f, ""))]
        if diffs:
            problems.append(
                f"{key[2]} {key[0]} {key[1]}: {', '.join(f'{f} {row[f]!r} vs {ours[f]!r}' for f in diffs)}")
        else:
            agreed += 1
    return checked, agreed, problems


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description="Merge per-currency SBI reference-rate CSVs into the SBI TT feed")
    ap.add_argument("--dir", required=True, help="folder holding SBI_REFERENCE_RATES_*.csv")
    ap.add_argument("--check", action="store_true", help="verify and report, write nothing")
    args = ap.parse_args(argv)

    from fetch_sbi_tt_rate import CSV_COLUMNS, build_workbooks

    folder = Path(args.dir)
    if not folder.is_dir():
        raise ImportError_(f"folder not found: {folder}")

    folder_rows = read_folder(folder)
    stored = load_csv()

    codes = sorted({r["currency"] for r in folder_rows})
    dates = sorted(r["card_date"] for r in folder_rows)
    print(f"{folder.name}: {len({r['_source'] for r in folder_rows})} files, "
          f"{len(codes)} currencies, {len(folder_rows)} rows "
          f"({dates[0]} .. {dates[-1]})")

    checked, agreed, problems = verify(folder_rows, stored)
    print(f"overlap with the feed: {checked} rows, {agreed} agree on all eight rates, "
          f"{len(problems)} disagree")
    for line in problems[:10]:
        print(f"  conflict: {line}", file=sys.stderr)
    if problems:
        print("Refusing to import: the folder contradicts rates SBI already published.",
              file=sys.stderr)
        return 1

    seen = {(r["card_date"], r["card_time"], r["currency"]) for r in stored}
    captured = dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat()

    new_rows: list[dict] = []
    empty = 0
    for row in folder_rows:
        key = (row["card_date"], row["card_time"], row["currency"])
        if key in seen:
            continue
        seen.add(key)
        # SBI published a card but quoted nothing for this currency: storing the
        # row would make a date lookup land on a row with no rates in it.
        if all(not row.get(field) for field in FIELDS):
            empty += 1
            continue
        record = {field: row.get(field, "") for field in CSV_COLUMNS}
        record["captured_utc"] = captured
        record["source_url"] = f"upload:{folder.name}/{row['_source']}"
        new_rows.append(record)

    per_currency: dict[str, int] = {}
    for row in new_rows:
        per_currency[row["currency"]] = per_currency.get(row["currency"], 0) + 1
    if empty:
        print(f"skipped {empty} rows where SBI quoted no rate for that currency at all")
    print(f"to import: {len(new_rows)} rows across {len(per_currency)} currencies")
    for code in sorted(per_currency, key=lambda c: -per_currency[c])[:6]:
        print(f"   {code:4} {per_currency[code]}")
    if len(per_currency) > 6:
        print(f"   … and {len(per_currency) - 6} more")

    if args.check:
        print("Check only: nothing written.")
        return 0
    if not new_rows:
        print("Nothing to import — the feed already holds every one of these days.")
        return 0

    merged = stored + new_rows
    merged.sort(key=lambda r: (r["card_date"], r["card_time"], r["currency"]))
    with CSV_PATH.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=CSV_COLUMNS)
        writer.writeheader()
        writer.writerows(merged)

    print(f"Imported {len(new_rows)} rows -> {CSV_PATH.relative_to(REPO_ROOT)} "
          f"({len(merged)} rows total)")
    written = build_workbooks()
    print(f"Rebuilt {len(written)} workbooks")
    return 0


if __name__ == "__main__":
    sys.exit(main())
