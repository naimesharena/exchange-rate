"""Tests for seeding SBI TT history out of the calculation workbook."""

from __future__ import annotations

import csv
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

from seed_sbi_history import (  # noqa: E402
    SHEET_TO_FIELDS,
    _value,
    earliest,
    read_history,
)


# --------------------------------------------------------------------------- #
# Cell normalisation — blanks must stay blank, never become a fake zero rate
# --------------------------------------------------------------------------- #
def test_numbers_become_clean_strings():
    assert _value(92.85) == "92.85"
    assert _value("66.1780") == "66.178"
    assert _value(71) == "71.0"


def test_blank_cells_are_none():
    assert _value(None) is None
    assert _value("") is None
    assert _value("   ") is None


def test_a_zero_cell_is_treated_as_not_quoted():
    """SBI prints 0 in columns it does not quote; storing 0.0 would read as a rate."""
    assert _value(0) is None
    assert _value(0.0) is None


def test_junk_is_none():
    assert _value("n/a") is None


# --------------------------------------------------------------------------- #
# Sheet reading
# --------------------------------------------------------------------------- #
def test_sheet_columns_map_to_the_csv_in_order():
    assert SHEET_TO_FIELDS == ["tt_buy", "tt_sell", "bill_buy", "bill_sell",
                               "card_buy", "card_sell", "cn_buy", "cn_sell"]
    assert len(SHEET_TO_FIELDS) == 8


@pytest.fixture()
def workbook(tmp_path):
    """A tiny stand-in for the calculation sheet's exchangerate tab."""
    from openpyxl import Workbook
    import datetime as dt

    wb = Workbook()
    ws = wb.active
    ws.title = "exchangerate"
    ws.append(["DATE", "TT BUY", "TT SELL", "BILL BUY", "BILL SELL",
               "FOREX TRAVEL CARD BUY", "FOREX TRAVEL CARD SELL", "CN BUY", "CN SELL"])
    # full card, with a timestamp exactly like the sheet carries
    ws.append([dt.datetime(2020, 1, 6, 9, 0), "71.65", "72.5", "71.59", "72.65",
               "71.0", "72.85", "70.7", "73.0"])
    # TT BUY only, midnight
    ws.append([dt.datetime(2016, 1, 4, 0, 0), "66.4623", None, None, None,
               None, None, None, None])
    # a blank row must be skipped
    ws.append([dt.datetime(2016, 1, 5, 0, 0), None, None, None, None,
               None, None, None, None])
    # the header must not be read as data
    ws.append(["DATE", None, None, None, None, None, None, None, None])
    path = tmp_path / "book.xlsx"
    wb.save(path)
    return path


def test_read_history_maps_every_sheet_column(workbook):
    rows = read_history(workbook)
    assert [r["card_date"] for r in rows] == ["2016-01-04", "2020-01-06"]
    assert [r["card_time"] for r in rows] == ["00:00", "09:00"]

    full = rows[1]
    assert full["currency"] == "USD" and full["unit"] == 1
    assert full["tt_buy"] == "71.65"
    assert full["tt_sell"] == "72.5"
    assert full["bill_buy"] == "71.59"
    assert full["bill_sell"] == "72.65"
    assert full["card_buy"] == "71.0"
    assert full["card_sell"] == "72.85"
    assert full["cn_buy"] == "70.7"
    assert full["cn_sell"] == "73.0"


def test_read_history_keeps_tt_only_rows_partial(workbook):
    row = read_history(workbook)[0]
    assert row["tt_buy"] == "66.4623"
    assert all(row[field] is None for field in SHEET_TO_FIELDS[1:])


def test_read_history_sorts_chronologically(workbook):
    dates = [r["card_date"] for r in read_history(workbook)]
    assert dates == sorted(dates)


# --------------------------------------------------------------------------- #
# Never overwrite a genuine live capture
# --------------------------------------------------------------------------- #
def test_earliest_ignores_other_currencies():
    rows = [{"currency": "EUR", "card_date": "2010-01-01"},
            {"currency": "USD", "card_date": "2026-12-11"}]
    assert earliest(rows, "USD") == "2026-12-11"


def test_earliest_is_none_when_the_currency_is_absent():
    assert earliest([{"currency": "EUR", "card_date": "2010-01-01"}], "USD") is None
