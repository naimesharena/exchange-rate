"""Tests for the Nasdaq OHLCV fetcher. Run: python -m pytest tests -q"""

from __future__ import annotations

import datetime as dt
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

from fetch_stock_history import (  # noqa: E402
    API_ROW_HORIZON,
    ETF_TICKERS,
    default_start,
    SHEET_COLUMNS,
    TICKERS,
    asset_class,
    parse_rows,
    parse_rows as _parse,
)

# Shape of a real api.nasdaq.com historical response.
PAYLOAD = {
    "data": {
        "symbol": "AMD",
        "totalRecords": 3,
        "tradesTable": {
            "headers": {"date": "Date", "close": "Close/Last", "volume": "Volume",
                        "open": "Open", "high": "High", "low": "Low"},
            "rows": [
                {"date": "12/11/2026", "close": "$92.70", "volume": "45,123,456",
                 "open": "$91.10", "high": "$93.05", "low": "$90.80"},
                {"date": "12/10/2026", "close": "$91.55", "volume": "38,999,001",
                 "open": "$92.00", "high": "$92.40", "low": "$90.95"},
                {"date": "12/09/2026", "close": "$94.20", "volume": "41,000,000",
                 "open": "$93.80", "high": "$94.60", "low": "$93.10"},
            ],
        },
    }
}


def test_sheet_columns_match_the_workbook():
    assert SHEET_COLUMNS == ["Date", "Close/Last", "Volume", "Open", "High", "Low"]


def test_parses_dollar_prices_and_comma_volumes():
    rows = parse_rows(PAYLOAD)
    first = rows[0]
    assert first["date"] == dt.date(2026, 12, 11)
    assert first["close"] == 92.70
    assert first["volume"] == 45123456
    assert first["open"] == 91.10
    assert first["high"] == 93.05
    assert first["low"] == 90.80


def test_parses_every_row():
    assert len(parse_rows(PAYLOAD)) == 3


def test_missing_close_is_dropped():
    """A null or zero close is not a usable trading row."""
    payload = {"data": {"tradesTable": {"rows": [
        {"date": "12/11/2026", "close": "N/A", "volume": "1", "open": "$1",
         "high": "$1", "low": "$1"},
        {"date": "12/10/2026", "close": "$0.00", "volume": "1", "open": "$1",
         "high": "$1", "low": "$1"},
        {"date": "12/09/2026", "close": "$5.00", "volume": "1", "open": "$4",
         "high": "$6", "low": "$3"},
    ]}}}
    rows = parse_rows(payload)
    assert len(rows) == 1
    assert rows[0]["date"] == dt.date(2026, 12, 9)


def test_empty_payload_is_not_an_error():
    assert parse_rows({}) == []
    assert parse_rows({"data": None}) == []


def test_bad_date_is_skipped():
    payload = {"data": {"tradesTable": {"rows": [
        {"date": "not-a-date", "close": "$5.00", "volume": "1"},
    ]}}}
    assert parse_rows(payload) == []


def test_etf_uses_the_etf_asset_class():
    assert asset_class("SOXX") == "etf"
    assert asset_class("AMd") == "stocks"      # case-insensitive
    assert ETF_TICKERS == {"SOXX"}


def test_default_start_reaches_past_the_api_horizon():
    assert default_start(dt.date(2026, 12, 13)) == dt.date(2015, 12, 16)


def test_row_horizon_is_about_ten_years_of_trading_days():
    """Nasdaq serves ~2,514 rows however wide the window; older data is unavailable."""
    assert 2500 <= API_ROW_HORIZON <= 2530


def test_all_fifteen_workbook_tickers_are_tracked():
    expected = {"GOOGL", "INTC", "AMD", "MSFT", "AVGO", "NVDA", "AAPL",
                "QCOM", "SNPS", "SOXX", "MU", "AMZN", "META", "SNDK", "ADBE"}
    assert set(TICKERS) == expected
    assert len(TICKERS) == 15
