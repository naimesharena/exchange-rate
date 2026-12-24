#!/usr/bin/env python3
"""Archive daily OHLCV history for the repository's tickers from Yahoo Finance.

On the first run (when the Yahoo CSV does not exist), fetches all history Yahoo
makes available for each symbol. Later runs refresh all available history from
each ticker's earliest stored date and rebuild a separate Excel workbook.

Yahoo's chart endpoint returns split-adjusted OHLC prices in ``indicators.quote``;
``adjclose`` is deliberately not used so columns match the Nasdaq workbook.
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import math
import os
import re
import sys
import time
import zipfile
from pathlib import Path
from typing import Any

# Intentionally duplicated as a standalone source adapter: Yahoo history can
# run and build its workbook without importing or depending on the Nasdaq fetcher.
TICKERS = ["GOOGL", "INTC", "AMD", "MSFT", "AVGO", "NVDA", "AAPL",
           "QCOM", "SNPS", "SOXX", "MU", "AMZN", "META", "SNDK", "ADBE"]
SHEET_COLUMNS = ["Date", "Close/Last", "Volume", "Open", "High", "Low"]

REPO_ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = REPO_ROOT / "data" / "yahoo-stock-history"
CSV_PATH = REPO_ROOT / "data" / "yahoo_stock_history.csv"
WORKBOOK_PATH = DATA_DIR / "US_Stock_History.xlsx"
HISTORY_PAGE_URL = "https://finance.yahoo.com/quote/{symbol}/history/"
CSV_COLUMNS = ["ticker", "date", "close", "volume", "open", "high", "low",
               "captured_utc", "source_url"]
EPOCH = dt.date(1970, 1, 1)
FIXED_TIMESTAMP = dt.datetime(2026, 1, 1, 0, 0, 0)


def save_if_changed(workbook, path: Path) -> bool:
    """Save a deterministic workbook only when its bytes have changed."""
    buffer = io.BytesIO()
    workbook.save(buffer)
    data = _pin_timestamps(buffer.getvalue())
    if path.exists() and path.read_bytes() == data:
        return False
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(data)
    return True


def _pin_timestamps(data: bytes) -> bytes:
    """Pin ZIP and document timestamps for reproducible XLSX output."""
    stamp = FIXED_TIMESTAMP.strftime("%Y-%m-%dT%H:%M:%SZ").encode()
    source = zipfile.ZipFile(io.BytesIO(data))
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as target:
        for item in source.infolist():
            payload = source.read(item.filename)
            if item.filename == "docProps/core.xml":
                for tag in (b"created", b"modified"):
                    payload = re.sub(
                        rb"(<dcterms:" + tag + rb"[^>]*>)[^<]*(</dcterms:" + tag + rb">)",
                        rb"\g<1>" + stamp + rb"\g<2>", payload)
            item.date_time = FIXED_TIMESTAMP.timetuple()[:6]
            target.writestr(item, payload)
    return output.getvalue()


def _iso_date(text: str) -> dt.date:
    try:
        return dt.date.fromisoformat(text)
    except ValueError as exc:
        raise argparse.ArgumentTypeError(f"expected YYYY-MM-DD, got {text!r}") from exc


def _finite_number(value: Any) -> float | None:
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def fetch_symbol(symbol: str, start: dt.date, end: dt.date,
                 *, attempts: int = 3) -> tuple[list[dict[str, Any]], str]:
    """Fetch one symbol via yfinance, which manages Yahoo's cookie/crumb flow."""
    import yfinance as yf

    url = HISTORY_PAGE_URL.format(symbol=symbol)
    errors: list[str] = []
    # Price repair needs scipy + scikit-learn (the yfinance[repair] extra). It is a
    # data-cleaning nicety, not a requirement, so fall back to no repair if those
    # packages are unavailable rather than failing the whole archive.
    options = {"interval": "1d", "auto_adjust": False, "actions": False,
               "repair": True, "raise_errors": True, "timeout": 45}
    for attempt in range(1, attempts + 1):
        try:
            ticker = yf.Ticker(symbol)
            if start == EPOCH:
                frame = ticker.history(period="max", **options)
            else:
                # yfinance's end argument is exclusive.
                frame = ticker.history(start=start.isoformat(),
                                       end=(end + dt.timedelta(days=1)).isoformat(),
                                       **options)
            if frame is None or frame.empty:
                raise RuntimeError("Yahoo returned an empty daily history table")
            rows: list[dict[str, Any]] = []
            for stamp, values in frame.iterrows():
                day = stamp.date() if hasattr(stamp, "date") else dt.date.fromisoformat(str(stamp)[:10])
                if not start <= day <= end:
                    continue
                close = _finite_number(values.get("Close"))
                if close is None or close <= 0:
                    continue
                volume = _finite_number(values.get("Volume"))
                rows.append({
                    "date": day, "close": close,
                    "open": _finite_number(values.get("Open")),
                    "high": _finite_number(values.get("High")),
                    "low": _finite_number(values.get("Low")),
                    "volume": int(volume) if volume is not None else None,
                })
            if not rows:
                raise RuntimeError("Yahoo history had no valid OHLC rows in the requested date range")
            rows.sort(key=lambda row: row["date"])
            return rows, url
        except ImportError as exc:
            if options["repair"] and "repair" in str(exc).lower():
                print(f"  warning: {symbol}: price repair is unavailable ({exc}); "
                      "continuing without repair", file=sys.stderr)
                options["repair"] = False
                continue
            errors.append(f"attempt {attempt}: {type(exc).__name__}: {exc}")
        except Exception as exc:  # yfinance surfaces several HTTP/client exception types
            errors.append(f"attempt {attempt}: {type(exc).__name__}: {exc}")
            if attempt < attempts:
                time.sleep(attempt * 2)
    raise RuntimeError("; ".join(errors))


def _num(value: Any) -> str:
    return "" if value is None else repr(value)


def update_csv(updates: dict[str, list[dict[str, Any]]], *,
               source_urls: dict[str, str] | None = None,
               dry_run: bool = False) -> int:
    """Upsert downloaded dates without dropping older history."""
    existing: dict[tuple[str, str], dict[str, str]] = {}
    if CSV_PATH.exists():
        with CSV_PATH.open(newline="", encoding="utf-8") as fh:
            existing = {(r["ticker"], r["date"]): r for r in csv.DictReader(fh)}
    captured = dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat()
    changed = 0
    source_urls = source_urls or {}
    for symbol, rows in updates.items():
        source_url = source_urls.get(symbol, HISTORY_PAGE_URL.format(symbol=symbol))
        for row in rows:
            day = row["date"].isoformat()
            key = (symbol, day)
            values = {
                "ticker": symbol, "date": day,
                "close": _num(row["close"]),
                "volume": "" if row["volume"] is None else str(row["volume"]),
                "open": _num(row["open"]), "high": _num(row["high"]),
                "low": _num(row["low"]),
                "captured_utc": captured, "source_url": source_url,
            }
            old = existing.get(key)
            if old and all(old.get(column, "") == values[column]
                           for column in ("close", "volume", "open", "high", "low")):
                continue
            existing[key] = values
            changed += 1
    if not dry_run and changed:
        CSV_PATH.parent.mkdir(parents=True, exist_ok=True)
        with CSV_PATH.open("w", newline="", encoding="utf-8") as fh:
            writer = csv.DictWriter(fh, fieldnames=CSV_COLUMNS)
            writer.writeheader()
            writer.writerows(existing[key] for key in sorted(existing))
    return changed


def _cell_date(value: Any) -> dt.date:
    if isinstance(value, dt.date):
        return value
    return dt.date.fromisoformat(str(value)[:10])


def _cell_number(value: Any) -> float | None:
    if value is None or value == "":
        return None
    return float(value)


def _cell_volume(value: Any) -> int | None:
    if value is None or value == "":
        return None
    return int(float(value))


def write_workbook(tickers: list[str],
                   history: dict[str, list[dict[str, Any]]],
                   path: Path,
                   updates: str = "Daily via .github/workflows/yahoo-stock-history.yml") -> Path:
    """Write the Yahoo workbook in the same layout as the Nasdaq archive.

    Rows may carry dates as ``date`` objects or ISO strings and prices as numbers
    or strings, so both the CSV archive and freshly fetched rows can be written.
    """
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    wb.remove(wb.active)
    bold = Font(bold=True)
    fill = PatternFill("solid", fgColor="DDEBF7")
    for ticker in tickers:
        ws = wb.create_sheet(ticker)
        ws.append(SHEET_COLUMNS)
        for row in sorted(history.get(ticker, []), key=lambda item: str(item["date"])):
            ws.append([
                _cell_date(row["date"]),
                _cell_number(row["close"]),
                _cell_volume(row["volume"]),
                _cell_number(row["open"]),
                _cell_number(row["high"]),
                _cell_number(row["low"]),
            ])
        for cell in ws[1]:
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
        for index, width in enumerate((12, 12, 14, 10, 10, 10), start=1):
            ws.column_dimensions[get_column_letter(index)].width = width
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:F{max(ws.max_row, 1)}"
    total = sum(len(rows) for rows in history.values())
    about = wb.create_sheet("About")
    for row in [
        ["Source", "Yahoo Finance chart history"],
        ["Source URL", "https://finance.yahoo.com/quote/<SYMBOL>/history/"],
        ["Columns", "Date | Close/Last | Volume | Open | High | Low"],
        ["Tickers", ", ".join(tickers)],
        ["History", "All daily history made available by Yahoo Finance for each ticker"],
        ["Price basis", "Yahoo split-adjusted OHLC; Adj Close is not used"],
        ["Updates", updates],
        ["Rows", total],
        ["Note", "Ticker inception/listing history and source coverage vary; non-trading days have no row"],
    ]:
        about.append(row)
    about.column_dimensions["A"].width = 18
    about.column_dimensions["B"].width = 100
    for cell in about["A"]:
        cell.font = bold
    for row in about.iter_rows():
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    path.parent.mkdir(parents=True, exist_ok=True)
    save_if_changed(wb, path)
    return path


def build_workbook(tickers: list[str] | None = None) -> Path:
    """Rebuild the CSV-backed workbook (used by --rebuild and the daily job)."""
    tickers = tickers or TICKERS
    history: dict[str, list[dict[str, Any]]] = {ticker: [] for ticker in tickers}
    if CSV_PATH.exists():
        with CSV_PATH.open(newline="", encoding="utf-8") as fh:
            for row in csv.DictReader(fh):
                if row["ticker"] in history:
                    history[row["ticker"]].append(row)
    return write_workbook(tickers, history, WORKBOOK_PATH)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Fetch Yahoo Finance history and update its Excel archive")
    parser.add_argument("--days", type=int, default=None,
                        help="refresh only this many recent calendar days (default: refresh all available history per ticker)")
    parser.add_argument("--from", dest="from_date", type=_iso_date,
                        help="explicit earliest date, YYYY-MM-DD")
    parser.add_argument("--dry-run", action="store_true", help="fetch and report without writing")
    parser.add_argument("--rebuild", action="store_true", help="rebuild workbook from the Yahoo CSV")
    args = parser.parse_args(argv)
    if args.rebuild:
        path = build_workbook()
        print(f"Rebuilt {path.relative_to(REPO_ROOT)}")
        return 0
    today = dt.datetime.now(dt.timezone.utc).date()
    if args.from_date and args.from_date > today:
        parser.error("--from must not be in the future")
    if args.days is not None and args.days < 1:
        parser.error("--days must be at least 1")
    stored_starts: dict[str, dt.date] = {}
    if CSV_PATH.exists():
        with CSV_PATH.open(newline="", encoding="utf-8") as fh:
            for row in csv.DictReader(fh):
                if row.get("ticker") in TICKERS:
                    date = dt.date.fromisoformat(row["date"])
                    ticker = row["ticker"]
                    stored_starts[ticker] = min(stored_starts.get(ticker, date), date)
    updates: dict[str, list[dict[str, Any]]] = {}
    source_urls: dict[str, str] = {}
    failures: list[str] = []
    for symbol in TICKERS:
        start = (args.from_date or (today - dt.timedelta(days=args.days)
                                   if args.days is not None
                                   else stored_starts.get(symbol, EPOCH)))
        print(f"Yahoo Finance {symbol}: {start} .. {today}")
        try:
            rows, url = fetch_symbol(symbol, start, today)
            updates[symbol] = rows
            source_urls[symbol] = url
            print(f"  {symbol}: {len(rows)} rows ({url})")
        except Exception as exc:  # noqa: BLE001 - report per-symbol failure, retain existing archive
            failures.append(symbol)
            print(f"  {symbol}: FETCH FAILED: {exc}", file=sys.stderr)
    if args.dry_run:
        print("Dry run: nothing written.")
        return 1 if failures else 0
    if len(failures) == len(TICKERS) and not CSV_PATH.exists():
        print("No Yahoo history was retrieved; not creating an empty archive.", file=sys.stderr)
        return 1
    added_or_corrected = update_csv(updates, source_urls=source_urls)
    path = build_workbook()
    print(f"Added/corrected {added_or_corrected} rows in {CSV_PATH.relative_to(REPO_ROOT)}")
    print(f"Workbook: {path.relative_to(REPO_ROOT)}")
    gh_output = os.environ.get("GITHUB_OUTPUT")
    if gh_output:
        with open(gh_output, "a", encoding="utf-8") as output:
            output.write(f"rows_changed={added_or_corrected}\n")
            output.write(f"symbols_failed={len(failures)}\n")
    if failures:
        print(f"Yahoo fetch was partial; failed symbols: {', '.join(failures)}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
