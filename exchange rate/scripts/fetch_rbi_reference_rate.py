#!/usr/bin/env python3
"""
Fetch the Reserve Bank of India (RBI) **reference rate** and store it per currency.

Source (official only)
----------------------
https://www.rbi.org.in/Scripts/ReferenceRateArchive.aspx

Since 10 July 2018 the reference rate is computed and announced by Financial
Benchmarks India Ltd (FBIL) and republished by the RBI in its Reference Rate
Archive, so the "RBI" and "FBIL" reference rate are the same published numbers.
The archive is an ASP.NET form: we GET it for a fresh __VIEWSTATE, then POST a
date range with chkAll, and read the resulting table.

Reference rates differ from the SBI card rates in `fetch_sbi_tt_rate.py`:
  * one mid-rate per business day (no buy/sell sides, no card/bill columns)
  * ~13:30 IST publication, and nothing at all on weekends or Mumbai holidays
  * covers a small currency set only: USD, GBP, EUR, JPY, AED, IDR, RUB
    (JPY is quoted per 100 units, IDR per 10,000)

Outputs
-------
data/RBI-reference-rate/<CCC>.xlsx    one workbook per currency
data/rbi_reference_rate.csv           tidy history: one row per currency per day
data/pdf/<YYYY>/<MM>/rbi-<date>.html  saved official page, as proof

Usage
-----
    python scripts/fetch_rbi_reference_rate.py               # catch up recent days
    python scripts/fetch_rbi_reference_rate.py --days 45     # wider catch-up window
    python scripts/fetch_rbi_reference_rate.py --backfill --from 2026-01-01
    python scripts/fetch_rbi_reference_rate.py --dry-run
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import os
import re
import sys
import time
from pathlib import Path

import requests

ARCHIVE_URL = "https://www.rbi.org.in/Scripts/ReferenceRateArchive.aspx"
FBIL_NOTE = "Computed by FBIL and republished by RBI (Reference Rate Archive)"

REPO_ROOT = Path(__file__).resolve().parent.parent
HISTORY_DIR = REPO_ROOT / "data" / "RBI-reference-rate"
PDF_ROOT = REPO_ROOT / "data" / "pdf"
CSV_PATH = REPO_ROOT / "data" / "rbi_reference_rate.csv"

CSV_COLUMNS = ["rate_date", "currency", "unit", "rate", "captured_utc",
               "source_url", "source"]

# Header text looks like "USD (INR / 1 USD)" or "JPY (INR / 100 JPY)".
_HEADER_RE = re.compile(r"INR\s*/\s*([\d,]+)\s*([A-Z]{3})", re.I)
_DATE_RE = re.compile(r"^(\d{1,2})/(\d{1,2})/(\d{4})$")

CURRENCY_NAMES = {
    "USD": "US Dollar", "GBP": "Pound Sterling", "EUR": "Euro",
    "JPY": "Japanese Yen", "AED": "UAE Dirham", "IDR": "Indonesian Rupiah",
    "RUB": "Russian Ruble",
}


# The archive's first published table.
ARCHIVE_START = dt.date(1998, 8, 25)


# --------------------------------------------------------------------------- #
# Saving
# --------------------------------------------------------------------------- #
# openpyxl stamps `modified` with the current time, so re-saving identical data
# produces a different file and the workflow commits nothing but a timestamp.
# A fixed timestamp makes the output deterministic, so an unchanged workbook is
# left alone on disk and the daily run stays quiet.
FIXED_TIMESTAMP = dt.datetime(2026, 1, 1, 0, 0, 0)


def save_if_changed(wb, path):
    """Write `wb` to `path` only when its content actually differs."""
    # Serialise first, then pin the timestamps inside the package: `wb.save()`
    # stamps `modified` with the current time after `wb.properties` is set, so
    # assigning it there has no effect on the bytes written.
    buffer = io.BytesIO()
    wb.save(buffer)
    data = _pin_timestamps(buffer.getvalue())
    path = Path(path)
    if path.exists() and path.read_bytes() == data:
        return False
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(data)
    return True


def _pin_timestamps(data: bytes) -> bytes:
    """Rewrite docProps/core.xml so created/modified are constant."""
    import re
    import zipfile

    stamp = FIXED_TIMESTAMP.strftime("%Y-%m-%dT%H:%M:%SZ").encode()
    source = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for item in source.infolist():
            payload = source.read(item.filename)
            if item.filename == "docProps/core.xml":
                for tag in (b"created", b"modified"):
                    payload = re.sub(
                        rb"(<dcterms:" + tag + rb"[^>]*>)[^<]*(</dcterms:" + tag + rb">)",
                        rb"\g<1>" + stamp + rb"\g<2>", payload)
            # Zip entries carry their own timestamp; pin it too, or the archive
            # bytes differ even when every member is identical.
            item.date_time = FIXED_TIMESTAMP.timetuple()[:6]
            target.writestr(item, payload)
    return out.getvalue()


class ParseError(RuntimeError):
    pass


def year_slices(start: dt.date, end: dt.date) -> list[tuple[dt.date, dt.date]]:
    """Split a long range into calendar-year chunks.

    One request per year keeps each POST small: a single 24-year range times out
    at the RBI end, while a year returns in a few seconds.
    """
    slices, cur = [], start
    while cur <= end:
        slice_end = min(dt.date(cur.year, 12, 31), end)
        slices.append((cur, slice_end))
        cur = dt.date(cur.year + 1, 1, 1)
    return slices


def covered_years(history: list[dict]) -> dict[int, int]:
    """Count stored USD rows per year, used to skip years already backfilled."""
    counts: dict[int, int] = {}
    for row in history:
        if row["currency"] != "USD":
            continue
        year = int(row["rate_date"][:4])
        counts[year] = counts.get(year, 0) + 1
    return counts


def page_path_for(day: dt.date) -> Path:
    """data/pdf/<YYYY>/<MM>/rbi-<YYYY-MM-DD>.html — the saved official page."""
    return PDF_ROOT / f"{day:%Y}" / f"{day:%m}" / f"rbi-{day:%Y-%m-%d}.html"


def workbook_path_for(currency: str) -> Path:
    return HISTORY_DIR / f"{currency.upper()}.xlsx"


# --------------------------------------------------------------------------- #
# Fetch
# --------------------------------------------------------------------------- #
def _session() -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent": ("Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
                       "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"),
        "Accept": "text/html,application/xhtml+xml,*/*",
        "Accept-Language": "en-IN,en;q=0.9",
    })
    return s


def _hidden_fields(html: str) -> dict[str, str]:
    from bs4 import BeautifulSoup

    soup = BeautifulSoup(html, "html.parser")
    return {
        i["name"]: (i.get("value") or "")
        for i in soup.find_all("input", {"type": "hidden"})
        if i.get("name")
    }


def fetch_range(start: dt.date, end: dt.date, *, timeout: int = 120) -> tuple[list, str]:
    """POST a date range to the RBI archive and parse the reference-rate table.

    Returns (rows, html) where each row is (date, {code: (rate, unit)}).
    """
    s = _session()
    page = s.get(ARCHIVE_URL, timeout=timeout)
    page.raise_for_status()

    data = _hidden_fields(page.text)
    data.update({
        "chkAll": "on",
        "txtFromDate": start.strftime("%d/%m/%Y"),
        "txtToDate": end.strftime("%d/%m/%Y"),
        "btnSubmit": "GO",
        "UsrFontCntr$txtSearch": "",
    })
    resp = s.post(ARCHIVE_URL, data=data, timeout=timeout)
    resp.raise_for_status()

    return parse_table(resp.text), resp.text


def parse_table(html: str) -> list:
    """Parse the RBI result table out of the archive page."""
    from bs4 import BeautifulSoup

    soup = BeautifulSoup(html, "html.parser")

    target = None
    for table in soup.find_all("table"):
        rows = table.find_all("tr")
        if not rows:
            continue
        header_text = rows[0].get_text(" ")
        if "Date" in header_text and _HEADER_RE.search(header_text):
            target = table
            break

    if target is None:
        raise ParseError("Reference-rate result table not found on the RBI page")

    rows = target.find_all("tr")
    header_cells = [c.get_text(" ", strip=True) for c in rows[0].find_all(["td", "th"])]

    # column index -> (currency code, unit)
    columns: dict[int, tuple[str, int]] = {}
    for idx, text in enumerate(header_cells):
        m = _HEADER_RE.search(text)
        if m:
            unit = int(m.group(1).replace(",", ""))
            columns[idx] = (m.group(2).upper(), unit)
    if not columns:
        raise ParseError("Could not map any currency columns from the RBI table header")

    # Older sheets put an extra cell or two ahead of the date column, which would
    # shift every value one column left. Anchor on the date cell and shift the
    # mapping by however far that row's date sits from the header's date.
    header_date_idx = next(
        (i for i, text in enumerate(header_cells) if "date" in text.lower()), 0
    )

    parsed = []
    for row in rows[1:]:
        cells = [c.get_text(" ", strip=True) for c in row.find_all(["td", "th"])]
        if not cells:
            continue
        row_date_idx = next(
            (i for i, text in enumerate(cells) if _DATE_RE.match(text.strip())), None
        )
        if row_date_idx is None:
            continue
        shift = row_date_idx - header_date_idx
        d = _DATE_RE.match(cells[row_date_idx].strip())
        if not d:
            continue
        day, month, year = (int(x) for x in d.groups())
        try:
            rate_date = dt.date(year, month, day)
        except ValueError:
            continue

        values: dict[str, tuple[float, int]] = {}
        for idx, (code, unit) in columns.items():
            target_idx = idx + shift
            if not 0 <= target_idx < len(cells):
                continue
            raw = cells[target_idx].replace(",", "").strip()
            if not raw or raw in {"-", "--"}:
                continue
            try:
                values[code] = (float(raw), unit)
            except ValueError:
                continue
        if values:
            parsed.append((rate_date, values))

    if not parsed:
        raise ParseError("RBI returned no reference-rate rows for the requested range")

    # Sanity: the reference rate must be plausible for USD. The archive runs from
    # 1998, when the rupee was around 40/USD and it has been as low as the high
    # 30s, so the band is deliberately wide — a column shift would still fall
    # outside it, while every genuine historical value stays inside.
    for _, values in parsed:
        if "USD" in values:
            usd = values["USD"][0]
            if not 20 <= usd <= 200:
                raise ParseError(f"USD reference rate {usd} looks wrong; refusing to record it")
            break

    return parsed


# --------------------------------------------------------------------------- #
# Storage
# --------------------------------------------------------------------------- #
def load_history() -> list[dict]:
    if not CSV_PATH.exists():
        return []
    with CSV_PATH.open(newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def ensure_schema() -> None:
    """Bring an older CSV up to the current columns (adds `source` = rbi)."""
    if not CSV_PATH.exists() or CSV_PATH.stat().st_size == 0:
        return
    with CSV_PATH.open(newline="", encoding="utf-8") as fh:
        reader = csv.DictReader(fh)
        rows, fields = list(reader), (reader.fieldnames or [])
    if "source" in fields or not rows:
        return
    for row in rows:
        row.setdefault("source", "rbi")
    with CSV_PATH.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=CSV_COLUMNS)
        writer.writeheader()
        writer.writerows(rows)


def append_history(rows) -> int:
    """Append (date, currency) pairs not already stored. Returns rows added."""
    ensure_schema()
    history = load_history()
    seen = {(r["rate_date"], r["currency"]) for r in history}

    captured = dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat()
    new_rows = []
    for rate_date, values in sorted(rows):
        for code in sorted(values):
            if (rate_date.isoformat(), code) in seen:
                continue
            rate, unit = values[code]
            new_rows.append({
                "rate_date": rate_date.isoformat(),
                "currency": code,
                "unit": unit,
                # repr() keeps the shortest exact round-trip form, so every
                # published digit survives (":g" would cut 121.0743 -> 121.074).
                "rate": repr(float(rate)),
                "captured_utc": captured,
                "source_url": ARCHIVE_URL,
                "source": "rbi",
            })

    if not new_rows:
        return 0

    CSV_PATH.parent.mkdir(parents=True, exist_ok=True)
    fresh = not CSV_PATH.exists() or CSV_PATH.stat().st_size == 0
    with CSV_PATH.open("a", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=CSV_COLUMNS)
        if fresh:
            writer.writeheader()
        writer.writerows(new_rows)
    return len(new_rows)


COLUMNS = ["DATE", "RBI REFERENCE RATE", "UNIT (FC)", "RATE PER 1 FC"]


def _write_currency_workbook(code: str, rows: list[dict]) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    unit = int(rows[0]["unit"]) if rows else 1
    name = CURRENCY_NAMES.get(code, code)

    wb = Workbook()
    ws = wb.active
    ws.title = code
    ws.append(COLUMNS)
    for r in rows:
        rate = float(r["rate"])
        ws.append([
            dt.date.fromisoformat(r["rate_date"]),
            rate,
            int(r["unit"]),
            rate / int(r["unit"]),   # normalised INR per 1 unit of the currency
        ])

    bold = Font(bold=True)
    fill = PatternFill("solid", fgColor="DDEBF7")
    for col in range(1, len(COLUMNS) + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = bold
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for cell in ws["A"][1:]:
        cell.number_format = "DD-MM-YYYY"
    for row in ws.iter_rows(min_row=2, min_col=2, max_col=2):
        for cell in row:
            cell.number_format = "0.0000"
    for row in ws.iter_rows(min_row=2, min_col=4, max_col=4):
        for cell in row:
            cell.number_format = "0.00000000"
    for i, w in enumerate([14, 20, 12, 16], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{max(ws.max_row, 1)}"

    about = wb.create_sheet("About")
    scale = (f"Published per {unit:,} units" if unit != 1 else "INR per 1 unit")
    for row in [
        ["Currency", f"{code} — {name}"],
        ["Rate type", "RBI / FBIL reference rate (mid-rate; no buy or sell side)"],
        ["Source", "Reserve Bank of India — Reference Rate Archive"],
        ["Source URL", ARCHIVE_URL],
        ["Computation", FBIL_NOTE],
        ["Publication", "Each Mumbai business day at about 13:30 IST; no weekend or holiday value"],
        ["Quoted unit", scale],
        ["Columns", "RBI REFERENCE RATE is as published; RATE PER 1 FC normalises any unit to one unit"],
        ["Updates", "Daily on business days via .github/workflows/rbi-reference-rate.yml"],
        ["Rows", len(rows)],
        ["Range", f"{rows[0]['rate_date']} to {rows[-1]['rate_date']}" if rows else "no data yet"],
        ["Not the same as SBI TT", "Rule 115/Rule 206 name the SBI TT buying rate, not this reference rate"],
    ]:
        about.append(row)
    about.column_dimensions["A"].width = 22
    about.column_dimensions["B"].width = 100
    for cell in about["A"][:]:
        cell.font = bold
    for row in about.iter_rows():
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    path = workbook_path_for(code)
    path.parent.mkdir(parents=True, exist_ok=True)
    save_if_changed(wb, path)
    return path


def build_workbooks(history: list[dict] | None = None) -> list[Path]:
    history = history if history is not None else load_history()
    history.sort(key=lambda r: (r["rate_date"], r["currency"]))

    by_currency: dict[str, list[dict]] = {}
    for row in history:
        by_currency.setdefault(row["currency"].upper(), []).append(row)

    return [_write_currency_workbook(code, rows)
            for code, rows in sorted(by_currency.items())]


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def _iso_date(value: str) -> dt.date:
    try:
        return dt.date.fromisoformat(value)
    except ValueError:
        raise argparse.ArgumentTypeError(f"expected YYYY-MM-DD, got {value!r}")


def _save_proof(rows, html: str, day: dt.date | None = None) -> Path | None:
    if not rows:
        return None
    latest = day or max(d for d, _ in rows)
    path = page_path_for(latest)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(html, encoding="utf-8")
    return path


def backfill_all(*, start: dt.date | None = None, resume: bool = True,
                 save_proof: bool = False) -> int:
    """Walk the archive year by year and store every reference rate.

    Each year is one POST. With `resume`, a year that already holds a plausible
    number of USD rows is skipped, so an interrupted backfill can simply be run
    again and will continue where it stopped.
    """
    today = dt.date.today()
    start = start or ARCHIVE_START
    end = today

    have = covered_years(load_history())
    slices = year_slices(start, end)

    total_added = 0
    for slice_start, slice_end in slices:
        year = slice_start.year
        if resume and year != today.year and have.get(year, 0) >= 200:
            print(f"  {year}: already stored ({have[year]} USD rows) — skipping")
            continue

        rows = []
        for attempt in range(1, 4):
            try:
                rows, html = fetch_range(slice_start, slice_end)
                break
            except Exception as exc:  # noqa: BLE001 - retry, then move on
                print(f"  {year}: attempt {attempt} failed ({type(exc).__name__}: {exc})",
                      file=sys.stderr)
                if attempt == 3:
                    print(f"  {year}: giving up for now; rerun to resume", file=sys.stderr)
                else:
                    time.sleep(5 * attempt)

        if not rows:
            continue

        added = append_history(rows)
        total_added += added
        if save_proof:
            _save_proof(rows, html)
        days = len({d for d, _ in rows})
        print(f"  {year}: {days} days "
              f"({min(d for d,_ in rows)} .. {max(d for d,_ in rows)}), "
              f"{added} new rows")

    written = build_workbooks()
    print(f"Backfill complete: {total_added} new rows, {len(written)} workbooks")
    return 0


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Fetch the RBI reference rate")
    ap.add_argument("--days", type=int, default=30,
                    help="how many days back to catch up (default 30)")
    ap.add_argument("--backfill", action="store_true",
                    help="fetch the whole range from --from to today")
    ap.add_argument("--from", dest="from_date", type=_iso_date,
                    help="start date for --backfill (YYYY-MM-DD)")
    ap.add_argument("--dry-run", action="store_true", help="parse but write nothing")
    ap.add_argument("--rebuild", action="store_true",
                    help="rebuild workbooks from the CSV, no download")
    ap.add_argument("--backfill-all", action="store_true",
                    help="walk the whole archive (1998 onward) year by year")
    ap.add_argument("--no-resume", action="store_true",
                    help="with --backfill-all, refetch years that are already stored")
    ap.add_argument("--save-proof", action="store_true",
                    help="with --backfill-all, also save the official page per year")
    args = ap.parse_args(argv)

    if args.backfill_all:
        return backfill_all(start=args.from_date, resume=not args.no_resume,
                            save_proof=args.save_proof)

    if args.rebuild:
        written = build_workbooks()
        print(f"Rebuilt {len(written)} workbooks in {HISTORY_DIR.relative_to(REPO_ROOT)}/")
        return 0

    today = dt.date.today()
    if args.backfill:
        if not args.from_date:
            ap.error("--backfill needs --from YYYY-MM-DD")
        start = args.from_date
    else:
        start = today - dt.timedelta(days=args.days)
    end = today

    print(f"RBI reference rate: requesting {start} .. {end}")
    rows, html = fetch_range(start, end)
    latest_published = max(d for d, _ in rows)
    lag = (today - latest_published).days
    print(f"  official rows returned: {len(rows)} "
          f"({min(d for d, _ in rows)} to {latest_published})")
    if lag > 7:
        print(f"  warning: the archive's newest rate is {lag} days old; "
              "RBI may be publishing late or the page may have changed",
              file=sys.stderr)

    codes = sorted({c for _, v in rows for c in v})
    latest_date, latest = max(rows, key=lambda r: r[0])
    print(f"  currencies: {', '.join(codes)}")
    for code in ("USD", "EUR", "GBP", "JPY"):
        if code in latest:
            rate, unit = latest[code]
            print(f"  {latest_date} {code}: {rate:g}  (INR per {unit:,})")

    if args.dry_run:
        print("Dry run: nothing written.")
        return 0

    added = append_history(rows)
    written = build_workbooks()
    proof = _save_proof(rows, html)
    if proof:
        print(f"  page saved: {proof.relative_to(REPO_ROOT)}")

    gh_output = os.environ.get("GITHUB_OUTPUT")
    if gh_output:
        with open(gh_output, "a", encoding="utf-8") as fh:
            fh.write(f"latest_date={latest_date}\n")
            fh.write(f"rows_added={added}\n")

    if added:
        print(f"Added {added} rows to {CSV_PATH.relative_to(REPO_ROOT)}")
    else:
        print("No new reference-rate rows — history unchanged.")
    print(f"Workbooks: {len(written)} in {HISTORY_DIR.relative_to(REPO_ROOT)}/")
    return 0


if __name__ == "__main__":
    sys.exit(main())
