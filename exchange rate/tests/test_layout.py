"""The data folders must keep the names the README and workflows promise.

`data/SBI-TT-rate/` and `data/RBI-reference-rate/` are the public paths users
link to, so a rename that misses a script or workflow silently writes into a
folder the workflow never commits.
"""

from __future__ import annotations

import sys
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "scripts"))

# The data/scripts are kept in the `exchange rate/` subdirectory, but GitHub
# Actions only discovers workflow files at the repository root.
WORKFLOWS = REPO_ROOT.parent / ".github" / "workflows"


def _import(name: str):
    return pytest.importorskip(name)


# --------------------------------------------------------------------------- #
# Folder names
# --------------------------------------------------------------------------- #
def test_sbi_workbooks_live_in_capitalised_folder():
    mod = _import("fetch_sbi_tt_rate")
    assert mod.HISTORY_DIR == REPO_ROOT / "data" / "SBI-TT-rate"


def test_rbi_workbooks_live_in_capitalised_folder():
    mod = _import("fetch_rbi_reference_rate")
    assert mod.HISTORY_DIR == REPO_ROOT / "data" / "RBI-reference-rate"


def test_both_folders_exist_on_disk():
    assert (REPO_ROOT / "data" / "SBI-TT-rate").is_dir()
    assert (REPO_ROOT / "data" / "RBI-reference-rate").is_dir()


# --------------------------------------------------------------------------- #
# Workflows must commit what the scripts write
# --------------------------------------------------------------------------- #
def test_sbi_workflow_commits_the_new_folder():
    text = (WORKFLOWS / "sbi-tt-rate.yml").read_text()
    assert "data/SBI-TT-rate" in text
    assert "data/history" not in text


def test_rbi_workflow_commits_the_new_folder():
    text = (WORKFLOWS / "rbi-reference-rate.yml").read_text()
    assert "data/RBI-reference-rate" in text
    assert "data/reference-rate" not in text


def test_yahoo_workflow_runs_and_commits_separate_archive():
    text = (WORKFLOWS / "yahoo-stock-excel.yml").read_text()
    assert "fetch_yahoo_stock_excel.py" in text
    assert "data/yahoo-stock-history/US_Stock_History.xlsx" in text


def test_yahoo_workflow_is_scheduled_daily_and_retired_csv_job_is_gone():
    text = (WORKFLOWS / "yahoo-stock-excel.yml").read_text()
    assert "schedule:" in text and "cron:" in text
    # The CSV-based Yahoo job wrote the same workbook and never succeeded.
    assert not (WORKFLOWS / "yahoo-stock-history.yml").exists()


def test_nasdaq_workflow_is_not_a_prerequisite_for_yahoo():
    text = (WORKFLOWS / "stock-history.yml").read_text()
    assert "fetch_yahoo_stock_history.py" not in text


# --------------------------------------------------------------------------- #
# No workflow may still point at the retired names
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize("name", ["sbi-tt-rate.yml", "rbi-reference-rate.yml",
                                  "stock-history.yml"])
def test_no_workflow_uses_the_old_folder_names(name):
    text = (WORKFLOWS / name).read_text()
    for stale in ("data/history", "data/reference-rate"):
        assert stale not in text, f"{name} still refers to {stale}"


# --------------------------------------------------------------------------- #
# Only feed workflows are kept: the probe/scratch helpers were removed
# --------------------------------------------------------------------------- #
def test_only_the_four_feeds_are_scheduled():
    scheduled = [p.name for p in WORKFLOWS.glob("*.yml")
                 if "cron:" in p.read_text()]
    assert sorted(scheduled) == ["rbi-reference-rate.yml", "sbi-tt-rate.yml",
                                 "stock-history.yml", "yahoo-stock-excel.yml"]


def test_no_temporary_workflows_remain():
    for path in WORKFLOWS.glob("*.yml"):
        assert "temporary" not in path.read_text().splitlines()[0].lower(), path.name
