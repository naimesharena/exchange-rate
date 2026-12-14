"""Tests for importing the pre-Nasdaq years out of the calculation workbook."""

from __future__ import annotations

import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

from import_workbook_history import (  # noqa: E402
    adjust_rows,
    leading_rows,
    overlap_factor,
    snap_factor,
)


def _theirs(date: str, close: float, volume: int | None = None) -> dict:
    return {"date": date, "close": close, "volume": volume,
            "open": None, "high": None, "low": None}


def _ours(date: str, close: float, volume: int | None = None) -> dict:
    return {"date": date, "close": repr(close),
            "volume": "" if volume is None else str(volume)}


# --------------------------------------------------------------------------- #
# Series verification
# --------------------------------------------------------------------------- #
def test_identical_series_has_factor_one():
    theirs = [_theirs("2020-01-02", 10.5), _theirs("2020-01-03", 11.25)]
    ours = {"2020-01-02": _ours("2020-01-02", 10.5),
            "2020-01-03": _ours("2020-01-03", 11.25)}
    median, spread = overlap_factor(theirs, ours)
    assert median == pytest.approx(1.0)
    assert spread == pytest.approx(0.0)
    assert snap_factor(median) == 1.0


def test_a_split_shows_up_as_a_constant_ratio():
    """SOXX before its 3-for-1: the sheet holds as-traded prices three times Nasdaq's."""
    theirs = [_theirs("2020-01-02", 31.5), _theirs("2020-01-03", 33.75)]
    ours = {"2020-01-02": _ours("2020-01-02", 10.5),
            "2020-01-03": _ours("2020-01-03", 11.25)}
    median, spread = overlap_factor(theirs, ours)
    assert median == pytest.approx(3.0)
    assert spread == pytest.approx(0.0)
    assert snap_factor(median) == 3.0


def test_eight_for_one_split_is_recognised():
    """SNDK's 8-for-1 took effect after the sheet's last row."""
    assert snap_factor(8.0) == 8.0
    assert snap_factor(7.99999) == 8.0


def test_a_drifting_ratio_is_not_a_split():
    """GOOGL's sheet drifts ~7% against Nasdaq — a different series, so no factor."""
    widths = [0.977, 0.980, 0.992, 0.998, 1.002, 1.006, 1.000]
    assert snap_factor(sum(widths) / len(widths)) is None


def test_ratio_that_is_not_a_tidy_split_is_rejected():
    assert snap_factor(1.37) is None
    assert snap_factor(2.5) is None


def test_overlap_factor_ignores_days_the_archive_lacks():
    theirs = [_theirs("2020-01-02", 10.0), _theirs("2015-08-03", 99.0)]
    ours = {"2020-01-02": _ours("2020-01-02", 10.0)}
    median, spread = overlap_factor(theirs, ours)
    assert median == pytest.approx(1.0)
    assert spread == pytest.approx(0.0)


def test_overlap_factor_without_shared_days_is_nan():
    median, _ = overlap_factor([_theirs("2015-08-03", 10.0)], {})
    assert median != median  # NaN


# --------------------------------------------------------------------------- #
# Re-basing
# --------------------------------------------------------------------------- #
def test_adjust_rows_divides_prices_and_multiplies_volume():
    rows = [{"date": "2016-07-05", "close": 60.0, "volume": 1000,
             "open": 59.4, "high": 60.6, "low": 58.8}]
    out = adjust_rows(rows, 3.0)
    assert out[0]["close"] == pytest.approx(20.0)
    assert out[0]["open"] == pytest.approx(19.8)
    assert out[0]["volume"] == 3000
    # the original list is untouched
    assert rows[0]["close"] == 60.0


def test_adjust_rows_leaves_factor_one_alone():
    rows = [{"date": "2016-07-05", "close": 60.0, "volume": 1000,
             "open": 59.4, "high": 60.6, "low": 58.8}]
    assert adjust_rows(rows, 1) == rows


def test_adjust_rows_tolerates_missing_open_high_low():
    rows = [{"date": "2016-07-05", "close": 30.0, "volume": None,
             "open": None, "high": None, "low": None}]
    out = adjust_rows(rows, 3.0)
    assert out[0]["close"] == pytest.approx(10.0)
    assert out[0]["open"] is None


# --------------------------------------------------------------------------- #
# Which rows are taken
# --------------------------------------------------------------------------- #
def test_leading_rows_takes_only_days_before_the_archive():
    theirs = [_theirs("2015-07-22", 2.0), _theirs("2015-07-21", 1.0),
              _theirs("2016-12-12", 3.0)]
    got = leading_rows(theirs, "2016-12-12")
    assert [r["date"] for r in got] == ["2015-07-21", "2015-07-22"]


def test_leading_rows_never_overwrites_archived_days():
    theirs = [_theirs("2017-01-03", 1.0), _theirs("2016-12-30", 2.0)]
    assert leading_rows(theirs, "2016-12-30") == []


def test_leading_rows_with_no_archive_takes_everything_in_order():
    theirs = [_theirs("2025-02-14", 2.0), _theirs("2025-02-13", 1.0)]
    assert [r["date"] for r in leading_rows(theirs, None)] == \
        ["2025-02-13", "2025-02-14"]
