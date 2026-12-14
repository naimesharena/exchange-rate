"""Tests for the NSE gap-filler. Run: python -m pytest tests -q"""

from __future__ import annotations

import datetime as dt
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

from fetch_nse_gap import (  # noqa: E402
    check_overlap,
    drop_outliers,
    month_windows,
    parse_trade_date,
    to_rows,
)


def test_parse_nse_trade_date():
    assert parse_trade_date("31-Dec-2019") == dt.date(2019, 12, 31)
    assert parse_trade_date("01-Jan-2022") == dt.date(2022, 1, 1)


def test_month_windows_never_exceed_a_month():
    wins = month_windows(dt.date(2018, 7, 25), dt.date(2018, 10, 5))
    assert wins == [
        (dt.date(2018, 7, 25), dt.date(2018, 7, 31)),
        (dt.date(2018, 8, 1), dt.date(2018, 8, 31)),
        (dt.date(2018, 9, 1), dt.date(2018, 9, 30)),
        (dt.date(2018, 10, 1), dt.date(2018, 10, 5)),
    ]


def test_month_windows_handle_december_rollover():
    assert month_windows(dt.date(2019, 12, 1), dt.date(2020, 1, 31)) == [
        (dt.date(2019, 12, 1), dt.date(2019, 12, 31)),
        (dt.date(2020, 1, 1), dt.date(2020, 1, 31)),
    ]


def test_to_rows_maps_columns_and_units():
    raw = [{
        "TRADE_DATE": "31-Dec-2019",
        "USDINR": 71.3449, "GBPINR": 93.5536, "EURINR": 79.883, "JPYINR": 65.37,
    }]
    day, values = to_rows(raw)[0]
    assert day == dt.date(2019, 12, 31)
    assert values["USD"] == (71.3449, 1)
    assert values["JPY"] == (65.37, 100)      # published per 100 yen


def test_to_rows_skips_blank_fields():
    raw = [{"TRADE_DATE": "02-Jan-2020", "USDINR": 71.2, "GBPINR": None,
            "EURINR": "", "JPYINR": "-"}]
    _, values = to_rows(raw)[0]
    assert set(values) == {"USD"}


def test_outlier_guard_drops_impossible_jump():
    """NSE carries corrupt rows (03-Jan-2022 USD 82.83 vs a true ~74.5)."""
    history = [{"rate_date": "2022-01-02", "currency": "USD", "rate": "74.5",
                "source": "nse"}]
    rows = [
        (dt.date(2022, 1, 3), {"USD": (82.8375, 1)}),
        (dt.date(2022, 1, 4), {"USD": (74.55, 1)}),
    ]
    kept, dropped = drop_outliers(rows, history)
    assert [d for d, _ in kept] == [dt.date(2022, 1, 4)]
    assert len(dropped) == 1 and "82.8375" in dropped[0]


def test_outlier_guard_allows_normal_move():
    history = [{"rate_date": "2019-01-01", "currency": "USD", "rate": "70.0",
                "source": "rbi"}]
    rows = [(dt.date(2019, 1, 2), {"USD": (70.4, 1)})]
    kept, dropped = drop_outliers(rows, history)
    assert len(kept) == 1 and not dropped


def test_overlap_check_matches_rbi_exactly():
    history = [
        {"rate_date": "2022-06-01", "currency": "USD", "rate": "77.6", "source": "rbi"},
        {"rate_date": "2022-06-02", "currency": "USD", "rate": "77.7", "source": "rbi"},
    ]
    rows = [
        (dt.date(2022, 6, 1), {"USD": (77.6, 1)}),
        (dt.date(2022, 6, 2), {"USD": (77.9, 1)}),
    ]
    matched, mismatched, notes = check_overlap(rows, history)
    assert (matched, mismatched) == (1, 1)
    assert "2022-06-02" in notes[0]


def test_outlier_guard_is_chronological_not_seeded_from_latest():
    """A historical fill must compare against the rate before the gap, not 2026."""
    history = [
        {"rate_date": "2018-07-24", "currency": "USD", "rate": "68.80", "source": "rbi"},
        {"rate_date": "2026-12-11", "currency": "USD", "rate": "92.70", "source": "rbi"},
    ]
    rows = [
        (dt.date(2018, 7, 25), {"USD": (68.8028, 1)}),
        (dt.date(2018, 7, 26), {"USD": (68.7017, 1)}),
    ]
    kept, dropped = drop_outliers(rows, history)
    assert len(kept) == 2 and not dropped


def test_outlier_guard_still_catches_a_corrupt_row_inside_the_gap():
    history = [{"rate_date": "2022-01-02", "currency": "USD", "rate": "74.40",
                "source": "rbi"}]
    rows = [(dt.date(2022, 1, 3), {"USD": (82.8375, 1)})]
    kept, dropped = drop_outliers(rows, history)
    assert not kept and len(dropped) == 1


def test_duplicate_day_guard_drops_copied_row():
    """NSE returns 30-Dec-2019 and 31-Dec-2019 identical for all currencies."""
    from fetch_nse_gap import drop_duplicate_days

    values = {"USD": (71.3449, 1), "GBP": (93.5536, 1)}
    rows = [
        (dt.date(2019, 12, 27), {"USD": (71.2214, 1), "GBP": (92.5532, 1)}),
        (dt.date(2019, 12, 30), values),
        (dt.date(2019, 12, 31), values),
    ]
    kept, dropped = drop_duplicate_days(rows)
    assert [d for d, _ in kept] == [dt.date(2019, 12, 27), dt.date(2019, 12, 30)]
    assert len(dropped) == 1 and "2019-12-31" in dropped[0]


def test_duplicate_day_guard_keeps_genuine_days():
    from fetch_nse_gap import drop_duplicate_days

    rows = [
        (dt.date(2020, 1, 1), {"USD": (71.3717, 1)}),
        (dt.date(2020, 1, 2), {"USD": (71.3429, 1)}),
    ]
    kept, dropped = drop_duplicate_days(rows)
    assert len(kept) == 2 and not dropped
