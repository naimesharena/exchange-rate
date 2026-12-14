"""Tests for merging the uploaded per-currency SBI CSVs into the TT feed."""

from __future__ import annotations

import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

from import_sbi_folder import (  # noqa: E402
    currency_of,
    normalise,
    parse_stamp,
    read_folder,
    verify,
)

HEADER = ("DATE,TT BUY,TT SELL,BILL BUY,BILL SELL,"
          "FOREX TRAVEL CARD BUY,FOREX TRAVEL CARD SELL,CN BUY,CN SELL\n")


# --------------------------------------------------------------------------- #
# Parsing the upload's date/time
# --------------------------------------------------------------------------- #
def test_stamp_uses_dot_as_the_minute_separator():
    """`9.00` is 09:00, not 9.00 decimal hours and not 9 minutes."""
    date, time = parse_stamp("04/01/2020 9.00")
    assert (date.year, date.month, date.day) == (2020, 1, 4)  # DD/MM/YYYY
    assert time == "09:00"


def test_stamp_keeps_afternoon_times():
    assert parse_stamp("11/12/2026 15.06")[1] == "15:06"
    assert parse_stamp("02/06/2026 14.40")[1] == "14:40"


def test_stamp_pads_a_single_digit_minute():
    assert parse_stamp("01/06/2026 9.5")[1] == "09:05"


def test_stamp_without_a_time_defaults_to_midnight():
    date, time = parse_stamp("01/01/2016")
    assert time == "00:00" and date.year == 2016


def test_blank_stamp_is_an_error():
    with pytest.raises(ValueError):
        parse_stamp("   ")


# --------------------------------------------------------------------------- #
# Zero means "not quoted"
# --------------------------------------------------------------------------- #
def test_zero_is_not_a_rate():
    assert normalise("0") is None
    assert normalise("0.0") is None


def test_real_rates_survive():
    assert normalise("71.65") == 71.65
    assert normalise("0.52") == 0.52


def test_junk_is_none():
    assert normalise("") is None
    assert normalise("n/a") is None


# --------------------------------------------------------------------------- #
# Folder reading
# --------------------------------------------------------------------------- #
def test_currency_comes_from_the_filename():
    assert currency_of("/x/SBI_REFERENCE_RATES_USD.csv") == "USD"
    assert currency_of("/x/SBI_REFERENCE_RATES_IDR.csv") == "IDR"


@pytest.fixture()
def folder(tmp_path):
    (tmp_path / "SBI_REFERENCE_RATES_USD.csv").write_text(
        HEADER +
        "04/01/2020 9.00,0,0,71.29,72.34,70.7,72.55,70.4,72.7\n"
        "06/01/2020 9.00,71.65,72.5,71.59,72.65,71,72.85,70.7,73\n",
        encoding="utf-8")
    (tmp_path / "SBI_REFERENCE_RATES_JPY.csv").write_text(
        HEADER + "06/01/2020 9.00,0,0,65.49,67.39,64.9,67.6,62.4,69.8\n",
        encoding="utf-8")
    return tmp_path


def test_read_folder_maps_columns_in_order(folder):
    rows = {r["currency"]: r for r in read_folder(folder)}
    usd = [r for r in read_folder(folder) if r["currency"] == "USD"][1]
    assert usd["tt_buy"] == "71.65"
    assert usd["tt_sell"] == "72.5"
    assert usd["bill_buy"] == "71.59"
    assert usd["bill_sell"] == "72.65"
    assert usd["card_buy"] == "71.0"
    assert usd["card_sell"] == "72.85"
    assert usd["cn_buy"] == "70.7"
    assert usd["cn_sell"] == "73.0"
    assert set(rows) == {"USD", "JPY"}


def test_read_folder_blank_where_the_publisher_wrote_zero(folder):
    usd = [r for r in read_folder(folder) if r["currency"] == "USD"][0]
    assert usd["tt_buy"] == "" and usd["tt_sell"] == ""
    assert usd["bill_buy"] == "71.29"   # the columns that were quoted survive


def test_read_folder_marks_hundred_unit_currencies(folder):
    rows = {r["currency"]: r for r in read_folder(folder)}
    assert rows["JPY"]["unit"] == 100
    assert rows["USD"]["unit"] == 1


def test_read_folder_rejects_a_file_with_the_wrong_columns(tmp_path):
    (tmp_path / "SBI_REFERENCE_RATES_USD.csv").write_text(
        "DATE,CLOSE\n04/01/2020 9.00,1\n", encoding="utf-8")
    with pytest.raises(SystemExit):
        read_folder(tmp_path)


def test_read_folder_needs_files(tmp_path):
    with pytest.raises(SystemExit):
        read_folder(tmp_path)


# --------------------------------------------------------------------------- #
# Verification against what SBI already published
# --------------------------------------------------------------------------- #
def _stored(date, time, cur, tt="71.65", cn="73"):
    return {"card_date": date, "card_time": time, "currency": cur,
            "tt_buy": tt, "tt_sell": "72.5", "bill_buy": "71.59",
            "bill_sell": "72.65", "card_buy": "71.0", "card_sell": "72.85",
            "cn_buy": "70.7", "cn_sell": cn}


def test_verify_accepts_agreeing_rows():
    folder_rows = [{"card_date": "2020-01-06", "card_time": "09:00", "currency": "USD",
                    "tt_buy": "71.65", "tt_sell": "72.5", "bill_buy": "71.59",
                    "bill_sell": "72.65", "card_buy": "71.0", "card_sell": "72.85",
                    "cn_buy": "70.7", "cn_sell": "73"}]
    checked, agreed, problems = verify(folder_rows, [_stored("2020-01-06", "09:00", "USD")])
    assert (checked, agreed) == (1, 1)
    assert problems == []


def test_verify_reports_a_contradiction():
    folder_rows = [{"card_date": "2020-01-06", "card_time": "09:00", "currency": "USD",
                    "tt_buy": "71.65", "tt_sell": "72.5", "bill_buy": "71.59",
                    "bill_sell": "72.65", "card_buy": "71.0", "card_sell": "72.85",
                    "cn_buy": "70.7", "cn_sell": "99"}]
    checked, agreed, problems = verify(folder_rows,
                                       [_stored("2020-01-06", "09:00", "USD")])
    assert checked == 1 and agreed == 0
    assert len(problems) == 1 and "cn_sell" in problems[0]


def test_verify_ignores_days_the_feed_does_not_have():
    folder_rows = [{"card_date": "2020-01-07", "card_time": "09:00", "currency": "USD"}]
    assert verify(folder_rows, [_stored("2020-01-06", "09:00", "USD")]) == (0, 0, [])
