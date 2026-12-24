#!/usr/bin/env python3
"""Fetch Yahoo Finance history and write one Excel workbook.

The workbook is laid out exactly like ``data/stock-history/US_Stock_History.xlsx``
(the Nasdaq archive): one sheet per ticker headed

    Date | Close/Last | Volume | Open | High | Low

plus an ``About`` sheet. Prices are Yahoo's split-adjusted OHLC; ``Adj Close`` is
deliberately not used, so the columns line up with the Nasdaq workbook.

Usage
-----
    python scripts/fetch_yahoo_stock_excel.py                  # all repository tickers, full history
    python scripts/fetch_yahoo_stock_excel.py --tickers AMD    # one ticker
    python scripts/fetch_yahoo_stock_excel.py --days 30        # recent window only
    python scripts/fetch_yahoo_stock_excel.py --dry-run        # fetch and report, write nothing
"""
from __future__ import annotations

import argparse
import datetime as dt
import sys
from pathlib import Path
from typing import Any

from fetch_yahoo_stock_history import (
    EPOCH,
    TICKERS,
    WORKBOOK_PATH,
    _iso_date,
    fetch_symbol,
    write_workbook,
)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Fetch Yahoo Finance history and write the stock-history Excel workbook")
    parser.add_argument("--tickers", type=str, default=None,
                        help="comma-separated tickers (default: the repository's stock list)")
    parser.add_argument("--days", type=int, default=None,
                        help="fetch only this many recent calendar days")
    parser.add_argument("--from", dest="from_date", type=_iso_date,
                        help="explicit earliest date, YYYY-MM-DD")
    parser.add_argument("--out", type=Path, default=WORKBOOK_PATH,
                        help=f"output workbook (default: {WORKBOOK_PATH.name} in the Yahoo folder)")
    parser.add_argument("--dry-run", action="store_true", help="fetch and report without writing")
    args = parser.parse_args(argv)

    if args.days is not None and args.days < 1:
        parser.error("--days must be at least 1")

    tickers = ([t.strip().upper() for t in args.tickers.split(",") if t.strip()]
               if args.tickers else list(TICKERS))
    if not tickers:
        parser.error("--tickers did not contain any symbols")

    today = dt.datetime.now(dt.timezone.utc).date()
    if args.from_date and args.from_date > today:
        parser.error("--from must not be in the future")

    start = args.from_date or (today - dt.timedelta(days=args.days)
                               if args.days is not None else EPOCH)

    history: dict[str, list[dict[str, Any]]] = {}
    failures: list[str] = []
    for symbol in tickers:
        print(f"Yahoo Finance {symbol}: {start} .. {today}")
        try:
            rows, _url = fetch_symbol(symbol, start, today)
        except Exception as exc:  # noqa: BLE001 - report per-symbol failure, keep the rest
            failures.append(symbol)
            print(f"  {symbol}: FETCH FAILED: {exc}", file=sys.stderr)
            continue
        if not rows:
            failures.append(symbol)
            print(f"  {symbol}: Yahoo returned no usable rows", file=sys.stderr)
            continue
        history[symbol] = rows
        print(f"  {symbol}: {len(rows)} rows")

    if not history:
        print("No Yahoo history was retrieved; not writing a workbook.", file=sys.stderr)
        return 1
    if args.dry_run:
        print("Dry run: nothing written.")
        return 1 if failures else 0

    path = write_workbook(
        tickers, history, args.out,
        updates="Daily after the US close via .github/workflows/yahoo-stock-excel.yml")
    print(f"Workbook: {path}")
    if failures:
        print(f"Yahoo fetch was partial; failed symbols: {', '.join(failures)}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
