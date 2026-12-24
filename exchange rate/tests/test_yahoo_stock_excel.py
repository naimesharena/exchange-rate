"""Tests for the Yahoo Finance -> Excel export (same layout as the Nasdaq workbook)."""
from __future__ import annotations

import datetime as dt
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

import fetch_stock_history as nasdaq  # noqa: E402
import fetch_yahoo_stock_excel as yahoo_excel  # noqa: E402
import fetch_yahoo_stock_history as yahoo  # noqa: E402


def _rows():
    day = dt.date(2026, 1, 2)
    return [
        {"date": day, "open": 10.25, "high": 12.0, "low": 9.75,
         "close": 11.5, "volume": 123456},
        {"date": dt.date(2026, 1, 5), "open": 11.0, "high": 11.8, "low": 10.9,
         "close": 11.2, "volume": 98765},
    ]


def test_export_matches_the_nasdaq_workbook_layout(tmp_path, monkeypatch):
    out = tmp_path / "US_Stock_History.xlsx"
    calls = []
    monkeypatch.setattr(yahoo_excel, "fetch_symbol",
                        lambda symbol, start, end: (calls.append(symbol) or (_rows(), "url")))
    code = yahoo_excel.main(["--tickers", "AMD,MSFT", "--out", str(out)])
    assert code == 0
    assert calls == ["AMD", "MSFT"]

    from openpyxl import load_workbook
    wb = load_workbook(out, data_only=True)
    assert wb.sheetnames == ["AMD", "MSFT", "About"]
    for sheet in ("AMD", "MSFT"):
        ws = wb[sheet]
        assert [c.value for c in ws[1]] == nasdaq.SHEET_COLUMNS
        assert [c.value for c in ws[2]] == [dt.datetime(2026, 1, 2), 11.5, 123456, 10.25, 12.0, 9.75]
        assert ws["A2"].number_format == "DD-MM-YYYY"
        assert ws["B2"].number_format == "0.0000"
        assert ws["C2"].number_format == "#,##0"
        assert ws.freeze_panes == "A2"
    about = {r[0]: r[1] for r in wb["About"].iter_rows(values_only=True)}
    assert about["Tickers"] == "AMD, MSFT"
    assert about["Rows"] == 4
    assert "Yahoo" in about["Source"]
    assert about["Updates"] == ("Daily after the US close via "
                               ".github/workflows/yahoo-stock-excel.yml")
    wb.close()


def test_export_writes_nothing_when_every_fetch_fails(tmp_path, monkeypatch):
    out = tmp_path / "US_Stock_History.xlsx"

    def boom(symbol, start, end):
        raise RuntimeError("Yahoo returned an empty daily history table")

    monkeypatch.setattr(yahoo_excel, "fetch_symbol", boom)
    assert yahoo_excel.main(["--tickers", "AMD", "--out", str(out)]) == 1
    assert not out.exists()


def test_export_keeps_symbols_that_succeeded(tmp_path, monkeypatch):
    out = tmp_path / "US_Stock_History.xlsx"

    def flaky(symbol, start, end):
        if symbol == "AMD":
            raise RuntimeError("rate limited")
        return _rows(), "url"

    monkeypatch.setattr(yahoo_excel, "fetch_symbol", flaky)
    assert yahoo_excel.main(["--tickers", "AMD,MSFT", "--out", str(out)]) == 1
    from openpyxl import load_workbook
    wb = load_workbook(out, read_only=True)
    assert wb.sheetnames == ["AMD", "MSFT", "About"]
    assert wb["MSFT"].max_row == 3  # header + two rows; AMD sheet stays header-only
    wb.close()


def test_write_workbook_accepts_csv_style_strings(tmp_path):
    out = tmp_path / "csv_style.xlsx"
    history = {"AMD": [{
        "date": "2026-01-02", "close": "11.5", "volume": "123456",
        "open": "10.25", "high": "12.0", "low": "9.75",
    }]}
    yahoo.write_workbook(["AMD"], history, out)
    from openpyxl import load_workbook
    wb = load_workbook(out, data_only=True)
    assert [c.value for c in wb["AMD"][2]] == [dt.datetime(2026, 1, 2), 11.5, 123456, 10.25, 12.0, 9.75]
    wb.close()


def test_export_uses_the_repository_ticker_list(tmp_path, monkeypatch):
    out = tmp_path / "US_Stock_History.xlsx"
    seen = []

    def record(symbol, start, end):
        seen.append(symbol)
        return [], "url"

    monkeypatch.setattr(yahoo_excel, "fetch_symbol", record)
    assert yahoo_excel.main(["--out", str(out)]) == 1  # empty rows -> no workbook
    assert seen == list(yahoo.TICKERS) == list(nasdaq.TICKERS)
    assert not out.exists()
