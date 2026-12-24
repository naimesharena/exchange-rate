"""Tests for the parallel Yahoo Finance stock archive."""
from __future__ import annotations

import csv
import datetime as dt
import sys
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

import fetch_yahoo_stock_history as yahoo  # noqa: E402
import fetch_stock_history as nasdaq  # noqa: E402


def test_source_adapters_have_same_ticker_list_and_sheet_layout():
    assert yahoo.TICKERS == nasdaq.TICKERS
    assert yahoo.SHEET_COLUMNS == nasdaq.SHEET_COLUMNS


def test_yfinance_fetch_uses_max_history_and_unadjusted_close(monkeypatch):
    day = dt.datetime(2026, 1, 2, tzinfo=dt.timezone.utc)
    rows = [{"Open": 10.25, "High": 12.0, "Low": 9.75,
             "Close": 11.5, "Adj Close": 10.1, "Volume": 123456}]
    frame = SimpleNamespace(empty=False, iterrows=lambda: iter([(day, rows[0])]))
    calls = []
    class FakeTicker:
        def history(self, **kwargs):
            calls.append(kwargs)
            return frame
    monkeypatch.setitem(sys.modules, "yfinance", SimpleNamespace(Ticker=lambda symbol: FakeTicker()))
    parsed, source = yahoo.fetch_symbol("AMD", yahoo.EPOCH, dt.date(2026, 1, 2), attempts=1)
    assert calls[0]["period"] == "max"
    assert calls[0]["auto_adjust"] is False
    assert calls[0]["interval"] == "1d"
    assert parsed == [{"date": dt.date(2026, 1, 2), "open": 10.25,
                       "high": 12.0, "low": 9.75, "close": 11.5,
                       "volume": 123456}]
    assert source == "https://finance.yahoo.com/quote/AMD/history/"


def test_yfinance_fetch_uses_requested_window_and_rejects_empty_data(monkeypatch):
    day = dt.datetime(2026, 1, 2, tzinfo=dt.timezone.utc)
    frame = SimpleNamespace(empty=False, iterrows=lambda: iter([
        (day, {"Open": 10, "High": 12, "Low": 9, "Close": 11, "Volume": 50}),
    ]))
    calls = []
    class FakeTicker:
        def history(self, **kwargs):
            calls.append(kwargs)
            return frame
    monkeypatch.setitem(sys.modules, "yfinance", SimpleNamespace(Ticker=lambda symbol: FakeTicker()))
    yahoo.fetch_symbol("AMD", dt.date(2026, 1, 1), dt.date(2026, 1, 2), attempts=1)
    assert calls[0]["start"] == "2026-01-01"
    assert calls[0]["end"] == "2026-01-03"  # yfinance end is exclusive
    monkeypatch.setitem(sys.modules, "yfinance", SimpleNamespace(
        Ticker=lambda symbol: SimpleNamespace(history=lambda **kwargs: SimpleNamespace(empty=True))))
    try:
        yahoo.fetch_symbol("AMD", dt.date(2026, 1, 1), dt.date(2026, 1, 2), attempts=1)
    except RuntimeError as exc:
        assert "empty daily history" in str(exc)
    else:
        raise AssertionError("Empty Yahoo results should be reported as fetch failures")


def test_csv_upserts_recent_rows_and_preserves_existing_history(tmp_path, monkeypatch):
    csv_path = tmp_path / "yahoo_stock_history.csv"
    monkeypatch.setattr(yahoo, "CSV_PATH", csv_path)
    columns = yahoo.CSV_COLUMNS
    with csv_path.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=columns)
        writer.writeheader()
        writer.writerow({"ticker": "AMD", "date": "2026-01-01", "close": "1.0",
                         "volume": "10", "open": "1.0", "high": "1.0", "low": "1.0",
                         "captured_utc": "old", "source_url": "old"})
    updates = {"AMD": [
        {"date": dt.date(2026, 1, 1), "close": 2.0, "volume": 20,
         "open": 1.5, "high": 2.5, "low": 1.25},
        {"date": dt.date(2026, 1, 2), "close": 3.0, "volume": 30,
         "open": 2.5, "high": 3.5, "low": 2.25},
    ]}
    changed = yahoo.update_csv(updates, source_urls={"AMD": "https://query2.finance.yahoo.com/amd"})
    assert changed == 2
    with csv_path.open(newline="", encoding="utf-8") as fh:
        rows = list(csv.DictReader(fh))
    assert [row["date"] for row in rows] == ["2026-01-01", "2026-01-02"]
    assert rows[0]["close"] == "2.0"
    assert rows[0]["source_url"].startswith("https://query2")


def test_workbook_uses_nasdaq_sheet_columns_and_new_folder(tmp_path, monkeypatch):
    csv_path = tmp_path / "yahoo_stock_history.csv"
    out_dir = tmp_path / "yahoo-stock-history"
    monkeypatch.setattr(yahoo, "CSV_PATH", csv_path)
    monkeypatch.setattr(yahoo, "DATA_DIR", out_dir)
    monkeypatch.setattr(yahoo, "WORKBOOK_PATH", out_dir / "US_Stock_History.xlsx")
    with csv_path.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=yahoo.CSV_COLUMNS)
        writer.writeheader()
        writer.writerow({"ticker": "AMD", "date": "2026-01-02", "close": "3.0",
                         "volume": "30", "open": "2.5", "high": "3.5", "low": "2.25",
                         "captured_utc": "now", "source_url": "yahoo"})
    path = yahoo.build_workbook()
    assert path == out_dir / "US_Stock_History.xlsx"
    original_bytes = path.read_bytes()
    yahoo.build_workbook()
    assert path.read_bytes() == original_bytes
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    assert wb.sheetnames == yahoo.TICKERS + ["About"]
    assert [cell.value for cell in wb["AMD"][1]] == yahoo.SHEET_COLUMNS
    assert [cell.value for cell in wb["AMD"][2]] == [
        dt.datetime(2026, 1, 2), 3, 30, 2.5, 3.5, 2.25]
    wb.close()


def test_fetch_falls_back_to_no_repair_when_scipy_is_missing(monkeypatch):
    day = dt.datetime(2026, 1, 2, tzinfo=dt.timezone.utc)
    frame = SimpleNamespace(empty=False, iterrows=lambda: iter([
        (day, {"Open": 10, "High": 12, "Low": 9, "Close": 11, "Volume": 50}),
    ]))
    calls = []

    class FakeTicker:
        def history(self, **kwargs):
            calls.append(dict(kwargs))
            if kwargs.get("repair"):
                raise ImportError("Price repair (repair=True) requires scipy and scikit-learn.")
            return frame

    monkeypatch.setitem(sys.modules, "yfinance", SimpleNamespace(Ticker=lambda symbol: FakeTicker()))
    rows, _source = yahoo.fetch_symbol("AMD", yahoo.EPOCH, dt.date(2026, 1, 2), attempts=3)
    assert [call["repair"] for call in calls] == [True, False]
    assert len(rows) == 1
