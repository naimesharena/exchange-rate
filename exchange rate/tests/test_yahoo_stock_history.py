"""Tests for the parallel Yahoo Finance stock archive."""
from __future__ import annotations

import csv
import datetime as dt
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

import fetch_yahoo_stock_history as yahoo  # noqa: E402
import fetch_stock_history as nasdaq  # noqa: E402


def test_source_adapters_have_same_ticker_list_and_sheet_layout():
    assert yahoo.TICKERS == nasdaq.TICKERS
    assert yahoo.SHEET_COLUMNS == nasdaq.SHEET_COLUMNS


def test_parse_yahoo_chart_to_shared_ohlcv_format():
    payload = {"chart": {"result": [{
        "timestamp": [1796947200, 1797033600],
        "indicators": {"quote": [{
            "open": [10.25, 11.0], "high": [12.0, 12.5],
            "low": [9.75, 10.5], "close": [11.5, 12.0],
            "volume": [123456, 234567],
        }], "adjclose": [{"adjclose": [10.1, 10.7]}]},
    }], "error": None}}
    parsed = yahoo.parse_chart(payload)
    assert len(parsed) == 2
    assert parsed[0]["date"] == dt.datetime.fromtimestamp(
        1796947200, tz=dt.timezone.utc).date()
    assert parsed[0] == {
        "date": dt.datetime.fromtimestamp(1796947200, tz=dt.timezone.utc).date(),
        "open": 10.25, "high": 12.0, "low": 9.75,
        "close": 11.5, "volume": 123456,
    }
    # The Yahoo adjusted close is intentionally ignored to match Nasdaq's OHLC basis.
    assert parsed[0]["close"] != payload["chart"]["result"][0]["indicators"]["adjclose"][0]["adjclose"][0]


def test_parse_chart_drops_null_closes_and_raises_chart_errors():
    assert yahoo.parse_chart({"chart": {"result": [{
        "timestamp": [1, 2], "indicators": {"quote": [{"close": [None, 5]}]},
    }]}}) == [{"date": dt.datetime.fromtimestamp(2, tz=dt.timezone.utc).date(),
             "close": 5.0, "open": None, "high": None, "low": None, "volume": None}]
    try:
        yahoo.parse_chart({"chart": {"error": {"code": "Not Found", "description": "bad symbol"}}})
    except ValueError as exc:
        assert "bad symbol" in str(exc)
    else:
        raise AssertionError("Yahoo chart errors should be surfaced")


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
