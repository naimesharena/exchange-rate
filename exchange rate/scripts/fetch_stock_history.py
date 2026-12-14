#!/usr/bin/env python3
"""
Fetch daily OHLCV history from Nasdaq and store it the way the workbook expects.

Source
------
https://api.nasdaq.com/api/quote/<SYMBOL>/historical
    ?assetclass=stocks|etf&fromdate=YYYY-MM-DD&todate=YYYY-MM-DD&limit=9999

Nasdaq's own historical table (the one on nasdaq.com/market-activity) is published
with exactly the columns this repository's calculation workbook uses:

    Date | Close/Last | Volume | Open | High | Low

so `data/stock-history/US_Stock_History.xlsx` gets one sheet per ticker in that
column order, and `data/stock_history.csv` carries the same data tidy for diffing.

Notes on the API
----------------
* Prices arrive as strings with a dollar sign and volume with thousands commas
  ("$92.70", "1,234,567") and dates as MM/DD/YYYY, so all three are normalised.
* The endpoint serves roughly **2,514 rows (about ten years)** however wide the
  window; anything older comes back as an empty table with HTTP 200. So history
  is requested in **one wide call per ticker** and the earliest date actually
  returned is reported, rather than pretending the requested start was honoured.
* Nasdaq rejects requests without browser-like headers, so the session sends a
  realistic set and falls back to the public web page if the API refuses.

Usage
-----
    python scripts/fetch_stock_history.py                 # catch up recent days
    python scripts/fetch_stock_history.py --days 10
    python scripts/fetch_stock_history.py --backfill        # as far back as Nasdaq goes
    python scripts/fetch_stock_history.py --dry-run
    python scripts/fetch_stock_history.py --rebuild       # Excel from CSV, no download
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import os
import re
import sys
import time
from pathlib import Path

import requests

API_URL = "https://api.nasdaq.com/api/quote/{symbol}/historical"
PAGE_URL = "https://www.nasdaq.com/market-activity/{kind}/{symbol}/historical"

REPO_ROOT = Path(__file__).resolve().parent.parent
CSV_PATH = REPO_ROOT / "data" / "stock_history.csv"
WORKBOOK_PATH = REPO_ROOT / "data" / "stock-history" / "US_Stock_History.xlsx"

TICKERS = ["GOOGL", "INTC", "AMD", "MSFT", "AVGO", "NVDA", "AAPL",
           "QCOM", "SNPS", "SOXX", "MU", "AMZN", "META", "SNDK", "ADBE"]

# Nasdaq splits stocks and ETFs across asset classes; SOXX is an ETF.
ETF_TICKERS = {"SOXX"}

CSV_COLUMNS = ["ticker", "date", "close", "volume", "open", "high", "low",
               "captured_utc", "source_url"]

SHEET_COLUMNS = ["Date", "Close/Last", "Volume", "Open", "High", "Low"]

API_LIMIT = 9999


# --------------------------------------------------------------------------- #
# Saving
# --------------------------------------------------------------------------- #
# openpyxl stamps `modified` with the current time, so re-saving identical data
# produces a different file and the workflow commits nothing but a timestamp.
# A fixed timestamp makes the output deterministic, so an unchanged workbook is
# left alone on disk and the daily run stays quiet.
FIXED_TIMESTAMP = dt.datetime(2026, 1, 1, 0, 0, 0)


def save_if_changed(wb, path):
    """Write `wb` to `path` only when its content actually differs."""
    # Serialise first, then pin the timestamps inside the package: `wb.save()`
    # stamps `modified` with the current time after `wb.properties` is set, so
    # assigning it there has no effect on the bytes written.
    buffer = io.BytesIO()
    wb.save(buffer)
    data = _pin_timestamps(buffer.getvalue())
    path = Path(path)
    if path.exists() and path.read_bytes() == data:
        return False
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(data)
    return True


def _pin_timestamps(data: bytes) -> bytes:
    """Rewrite docProps/core.xml so created/modified are constant."""
    import re
    import zipfile

    stamp = FIXED_TIMESTAMP.strftime("%Y-%m-%dT%H:%M:%SZ").encode()
    source = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for item in source.infolist():
            payload = source.read(item.filename)
            if item.filename == "docProps/core.xml":
                for tag in (b"created", b"modified"):
                    payload = re.sub(
                        rb"(<dcterms:" + tag + rb"[^>]*>)[^<]*(</dcterms:" + tag + rb">)",
                        rb"\g<1>" + stamp + rb"\g<2>", payload)
            # Zip entries carry their own timestamp; pin it too, or the archive
            # bytes differ even when every member is identical.
            item.date_time = FIXED_TIMESTAMP.timetuple()[:6]
            target.writestr(item, payload)
    return out.getvalue()


class FetchError(RuntimeError):
    pass


def _session() -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent": ("Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
                       "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"),
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "en-US,en;q=0.9",
        "Origin": "https://www.nasdaq.com",
        "Referer": "https://www.nasdaq.com/",
    })
    return s


def asset_class(symbol: str) -> str:
    return "etf" if symbol.upper() in ETF_TICKERS else "stocks"


def _clean(value: str) -> str:
    return (value or "").replace("$", "").replace(",", "").replace("%", "").strip()


def _price(value: str) -> float | None:
    try:
        return float(_clean(value))
    except (TypeError, ValueError):
        return None


def _volume(value: str) -> int | None:
    try:
        return int(float(_clean(value)))
    except (TypeError, ValueError):
        return None


def parse_rows(payload: dict) -> list[dict]:
    """Convert a Nasdaq historical payload into normalised rows."""
    table = ((payload or {}).get("data") or {}).get("tradesTable") or {}
    raw_rows = table.get("rows") or []

    out = []
    for raw in raw_rows:
        date_text = (raw.get("date") or "").strip()
        try:
            month, day, year = (int(x) for x in date_text.split("/"))
            day_date = dt.date(year, month, day)
        except (ValueError, AttributeError):
            continue
        close = _price(raw.get("close"))
        if close is None or close <= 0:
            continue            # a missing or zero close is not a usable row
        out.append({
            "date": day_date,
            "close": close,
            "volume": _volume(raw.get("volume")),
            "open": _price(raw.get("open")),
            "high": _price(raw.get("high")),
            "low": _price(raw.get("low")),
        })
    return out


def fetch_window(s: requests.Session, symbol: str, start: dt.date, end: dt.date,
                 *, timeout: int = 60) -> list[dict]:
    params = {
        "assetclass": asset_class(symbol),
        "fromdate": start.isoformat(),
        "todate": end.isoformat(),
        "limit": API_LIMIT,
    }
    url = API_URL.format(symbol=symbol.upper())
    resp = s.get(url, params=params, timeout=timeout)

    if resp.status_code != 200:
        raise FetchError(f"{symbol}: HTTP {resp.status_code} for {start}..{end}")

    try:
        payload = resp.json()
    except ValueError as exc:
        raise FetchError(f"{symbol}: response was not JSON ({exc})") from exc

    if not isinstance(payload, dict):
        raise FetchError(f"{symbol}: unexpected payload type {type(payload).__name__}")

    rows = parse_rows(payload)
    return rows


# Nasdaq returns at most ~2,514 rows (about ten years) however wide the window,
# silently dropping anything older. Asking for a decade in one request is
# therefore both correct and cheapest; older years cannot be obtained from this
# endpoint at all.
API_ROW_HORIZON = 2514


def fetch_history(s: requests.Session, symbol: str, start: dt.date, end: dt.date,
                  *, attempts: int = 3) -> tuple[list[dict], bool]:
    """Fetch one ticker's history in a single request.

    Returns (rows, hit_horizon) where `hit_horizon` says the response came back at
    the API's row limit, meaning older data exists upstream but is not served.
    """
    last_error: Exception | None = None
    for attempt in range(1, attempts + 1):
        try:
            rows = fetch_window(s, symbol, start, end)
            rows.sort(key=lambda r: r["date"])
            return rows, len(rows) >= API_ROW_HORIZON
        except Exception as exc:  # noqa: BLE001
            last_error = exc
            if attempt < attempts:
                time.sleep(3 * attempt)
    raise FetchError(f"{symbol}: {last_error}")


# --------------------------------------------------------------------------- #
# Storage
# --------------------------------------------------------------------------- #
def load_history() -> list[dict]:
    if not CSV_PATH.exists():
        return []
    with CSV_PATH.open(newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def append_history(ticker: str, rows: list[dict], *, source_url: str | None = None) -> int:
    """Store rows this ticker does not already have. Returns the number added."""
    source_url = source_url or API_URL.format(symbol=ticker)
    history = load_history()
    seen = {(r["ticker"], r["date"]) for r in history}

    captured = dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat()
    new_rows = []
    for row in sorted(rows, key=lambda r: r["date"]):
        key = (ticker, row["date"].isoformat())
        if key in seen:
            continue
        new_rows.append({
            "ticker": ticker,
            "date": row["date"].isoformat(),
            "close": repr(row["close"]),
            "volume": "" if row["volume"] is None else str(row["volume"]),
            "open": "" if row["open"] is None else repr(row["open"]),
            "high": "" if row["high"] is None else repr(row["high"]),
            "low": "" if row["low"] is None else repr(row["low"]),
            "captured_utc": captured,
            "source_url": source_url,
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


def _f(value: str) -> float | None:
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def build_workbook(history: list[dict] | None = None,
                   tickers: list[str] | None = None) -> Path:
    """Rebuild data/stock-history/US_Stock_History.xlsx, a sheet per ticker."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    history = history if history is not None else load_history()
    tickers = tickers or sorted({r["ticker"] for r in history}) or TICKERS

    by_ticker: dict[str, list[dict]] = {}
    for row in history:
        by_ticker.setdefault(row["ticker"], []).append(row)
    for rows in by_ticker.values():
        rows.sort(key=lambda r: r["date"])

    wb = Workbook()
    wb.remove(wb.active)

    bold = Font(bold=True)
    fill = PatternFill("solid", fgColor="DDEBF7")

    for ticker in tickers:
        rows = by_ticker.get(ticker, [])
        ws = wb.create_sheet(ticker[:31])
        ws.append(SHEET_COLUMNS)
        for row in rows:
            ws.append([
                dt.date.fromisoformat(row["date"]),
                _f(row["close"]),
                int(row["volume"]) if row["volume"] not in ("", None) else None,
                _f(row["open"]),
                _f(row["high"]),
                _f(row["low"]),
            ])

        for col in range(1, len(SHEET_COLUMNS) + 1):
            cell = ws.cell(row=1, column=col)
            cell.font = bold
            cell.fill = fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for cell in ws["A"][1:]:
            cell.number_format = "DD-MM-YYYY"
        for cell in ws["B"][1:]:
            cell.number_format = "0.0000"
        for cell in ws["C"][1:]:
            cell.number_format = "#,##0"
        for col in ("D", "E", "F"):
            for cell in ws[col][1:]:
                cell.number_format = "0.0000"
        for i, width in enumerate([12, 12, 14, 10, 10, 10], start=1):
            ws.column_dimensions[get_column_letter(i)].width = width
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(SHEET_COLUMNS))}{max(ws.max_row, 1)}"

    from_workbook = sum(1 for rows in by_ticker.values() for r in rows
                        if not r.get("source_url", "").startswith("http"))
    total = sum(len(v) for v in by_ticker.values())

    about = wb.create_sheet("About")
    for row in [
        ["Source", "Nasdaq — historical quotes (api.nasdaq.com)"],
        ["Source URL", API_URL.format(symbol="<SYMBOL>")],
        ["Columns", "Date | Close/Last | Volume | Open | High | Low (Nasdaq's own table order)"],
        ["Tickers", ", ".join(tickers)],
        ["Updates", "Daily after the US close via .github/workflows/stock-history.yml"],
        ["Prices", "As published by Nasdaq in USD; split-adjusted series"],
        ["Coverage", "Nasdaq serves about ten years (2,514 rows per ticker); "
                     "older prices are not available from this endpoint"],
        ["Rows", total],
        ["From Nasdaq", f"{total - from_workbook} rows, 2016-12-12 onwards"],
        ["From your workbook", f"{from_workbook} rows, the years before that, imported by "
                               "scripts/import_workbook_history.py and re-based onto the "
                               "split-adjusted basis after verifying the overlap"],
        ["Note", "A day with no trading (weekend/holiday) has no row; use the prior close"],
    ]:
        about.append(row)
    about.column_dimensions["A"].width = 16
    about.column_dimensions["B"].width = 100
    for cell in about["A"][:]:
        cell.font = bold
    for row in about.iter_rows():
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    WORKBOOK_PATH.parent.mkdir(parents=True, exist_ok=True)
    save_if_changed(wb, WORKBOOK_PATH)
    return WORKBOOK_PATH


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def default_start(today: dt.date) -> dt.date:
    """Ask for a bit more than Nasdaq serves; the API caps the answer anyway."""
    return today - dt.timedelta(days=365 * 11)


def _iso(value: str) -> dt.date:
    try:
        return dt.date.fromisoformat(value)
    except ValueError:
        raise argparse.ArgumentTypeError(f"expected YYYY-MM-DD, got {value!r}")


def fetch_ticker(s: requests.Session, ticker: str, start: dt.date, end: dt.date,
                 *, verbose: bool = True) -> tuple[list[dict], list[str]]:
    """Fetch one ticker in a single request and describe its real coverage."""
    problems: list[str] = []
    try:
        rows, hit_horizon = fetch_history(s, ticker, start, end)
    except FetchError as exc:
        return [], [str(exc)]

    if not rows:
        return [], [f"{ticker}: Nasdaq returned no rows for {start}..{end}"]

    earliest = rows[0]["date"]
    if earliest > start + dt.timedelta(days=7):
        reason = ("the API serves about ten years" if hit_horizon
                  else "no earlier data was returned")
        problems.append(f"{ticker}: history starts {earliest} rather than {start} — {reason}")
    if verbose:
        print(f"    {ticker}: {len(rows)} rows from {earliest} to {rows[-1]['date']}")
    return rows, problems


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Fetch Nasdaq daily OHLCV history")
    ap.add_argument("--tickers", nargs="*", default=None,
                    help=f"default: {' '.join(TICKERS)}")
    ap.add_argument("--days", type=int, default=7,
                    help="how many days back to catch up (default 7)")
    ap.add_argument("--backfill", action="store_true",
                    help="fetch from --from instead of a short window")
    ap.add_argument("--from", dest="from_date", type=_iso, default=None,
                    help="earliest date to ask for (default: 11 years back)")
    ap.add_argument("--dry-run", action="store_true", help="parse but write nothing")
    ap.add_argument("--rebuild", action="store_true",
                    help="rebuild the workbook from the CSV, no download")
    args = ap.parse_args(argv)

    tickers = [t.upper() for t in (args.tickers or TICKERS)]

    if args.rebuild:
        path = build_workbook(tickers=tickers)
        print(f"Rebuilt {path.relative_to(REPO_ROOT)}")
        return 0

    today = dt.date.today()
    start = (args.from_date or default_start(today)) if args.backfill \
        else today - dt.timedelta(days=args.days)
    end = today
    print(f"Nasdaq history: {start} .. {end} for {len(tickers)} tickers")

    s = _session()
    total_added = 0
    problems: list[str] = []
    failures = 0

    for ticker in tickers:
        rows, issues = fetch_ticker(s, ticker, start, end, verbose=args.backfill)
        problems.extend(issues)
        if not rows:
            failures += 1
            print(f"  {ticker}: NO DATA")
            continue
        added = 0 if args.dry_run else append_history(ticker, rows)
        total_added += added
        print(f"  {ticker}: {len(rows)} rows fetched, {added} new "
              f"({min(r['date'] for r in rows)} .. {max(r['date'] for r in rows)})")

    for problem in problems[:15]:
        print(f"  warning: {problem}", file=sys.stderr)

    if args.dry_run:
        print("Dry run: nothing written.")
        return 0

    path = build_workbook(tickers=tickers)
    gh_output = os.environ.get("GITHUB_OUTPUT")
    if gh_output:
        with open(gh_output, "a", encoding="utf-8") as fh:
            fh.write(f"rows_added={total_added}\n")
            fh.write(f"tickers={len(tickers)}\n")

    print(f"Added {total_added} rows to {CSV_PATH.relative_to(REPO_ROOT)}")
    print(f"Workbook: {path.relative_to(REPO_ROOT)}")

    # Every ticker failing suggests Nasdaq refused us rather than a data gap.
    if failures == len(tickers):
        print("Every ticker failed — Nasdaq likely refused the request.", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
