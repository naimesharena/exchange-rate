"""Workbook output must be byte-identical when the data has not changed.

openpyxl stamps the save time into `docProps/core.xml` and into every zip entry,
so before this was pinned, every daily run rewrote all 38 workbooks and committed
a diff containing nothing but timestamps.
"""

from __future__ import annotations

import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

pytest.importorskip("openpyxl")

import fetch_rbi_reference_rate as rbi  # noqa: E402
import fetch_sbi_tt_rate as sbi  # noqa: E402
import fetch_stock_history as stock  # noqa: E402


@pytest.fixture()
def small_workbook():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "USD"
    ws.append(["DATE", "VALUE"])
    ws.append([1, 2.5])
    return wb


def test_same_workbook_saves_to_identical_bytes(small_workbook):
    import io
    first = io.BytesIO()
    small_workbook.save(first)
    second = io.BytesIO()
    small_workbook.save(second)
    assert rbi._pin_timestamps(first.getvalue()) == rbi._pin_timestamps(second.getvalue())


def test_pinning_is_stable_across_calls(small_workbook):
    import io
    buf = io.BytesIO()
    small_workbook.save(buf)
    once = rbi._pin_timestamps(buf.getvalue())
    twice = rbi._pin_timestamps(once)
    assert once == twice, "pinning must be idempotent"


def test_pinned_sheet_data_is_untouched(small_workbook, tmp_path):
    from openpyxl import load_workbook
    path = tmp_path / "book.xlsx"
    assert rbi.save_if_changed(small_workbook, path) is True
    wb = load_workbook(path)
    assert [c.value for c in wb["USD"][2]] == [1, 2.5]


def test_second_save_reports_no_change(small_workbook, tmp_path):
    path = tmp_path / "book.xlsx"
    assert rbi.save_if_changed(small_workbook, path) is True
    stamp = path.stat().st_mtime_ns
    assert rbi.save_if_changed(small_workbook, path) is False
    assert path.stat().st_mtime_ns == stamp, "the file must not be rewritten"


def test_changed_data_is_written(small_workbook, tmp_path):
    path = tmp_path / "book.xlsx"
    rbi.save_if_changed(small_workbook, path)
    small_workbook["USD"].append([3, 4.5])
    assert rbi.save_if_changed(small_workbook, path) is True


def test_every_writer_uses_the_same_guard():
    for module in (rbi, sbi, stock):
        assert hasattr(module, "save_if_changed")
        assert hasattr(module, "_pin_timestamps")
        source = Path(module.__file__).read_text()
        direct = [line for line in source.splitlines()
                  if "wb.save(" in line and "wb.save(buffer)" not in line
                  and not line.lstrip().startswith("#")]
        assert direct == [], f"{module.__name__} still calls wb.save() directly: {direct}"
