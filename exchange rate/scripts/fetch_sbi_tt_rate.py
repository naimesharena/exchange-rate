#!/usr/bin/env python3
"""
Fetch the State Bank of India (SBI) daily "FOREX CARD RATES" sheet and store the
TT (telegraphic transfer) buying/selling rates for every currency SBI publishes.

SBI publishes one PDF per business day at a stable URL:
    https://sbi.bank.in/documents/16012/1400784/FOREX_CARD_RATES.pdf

The PDF always shows the *current* card. To build a history we run this script on
a schedule (see .github/workflows/sbi-tt-rate.yml): each run reads the PDF date
stamped inside the file and appends a new row per currency only when that
(date, time) pair is not already recorded.

Outputs
-------
data/sbi_forex_card_rates.csv   long/tidy history, one row per currency per card
data/SBI_TT_Rates.xlsx          Excel workbook, USD sheet + all-currency sheet

Usage
-----
    python scripts/fetch_sbi_tt_rate.py              # fetch, append, rebuild xlsx
    python scripts/fetch_sbi_tt_rate.py --dry-run    # fetch + parse, write nothing
    python scripts/fetch_sbi_tt_rate.py --pdf x.pdf  # parse a local file instead
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import os
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

import requests

PRIMARY_URL = "https://sbi.bank.in/documents/16012/1400784/FOREX_CARD_RATES.pdf"
FALLBACK_URL = "https://www.sbi.co.in/documents/16012/1400784/FOREX_CARD_RATES.pdf"

REPO_ROOT = Path(__file__).resolve().parent.parent
HISTORY_DIR = REPO_ROOT / "data" / "SBI-TT-rate"  # per-currency workbooks
PDF_ROOT = REPO_ROOT / "data" / "pdf"              # pdf/<YYYY>/<MM>/<YYYY-MM-DD>.pdf
CSV_PATH = REPO_ROOT / "data" / "sbi_forex_card_rates.csv"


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


def pdf_path_for(card_date: dt.date) -> Path:
    """data/pdf/<YYYY>/<MM>/<YYYY-MM-DD>.pdf — one file per card date."""
    return PDF_ROOT / f"{card_date:%Y}" / f"{card_date:%m}" / f"{card_date:%Y-%m-%d}.pdf"


def workbook_path_for(currency: str) -> Path:
    """data/SBI-TT-rate/<CCC>.xlsx — one workbook per currency."""
    return HISTORY_DIR / f"{currency.upper()}.xlsx"

CSV_COLUMNS = [
    "card_date",       # date printed on the SBI sheet, YYYY-MM-DD
    "card_time",       # time printed on the SBI sheet, 24h HH:MM (IST)
    "currency",        # ISO code, e.g. USD
    "unit",            # 1, or 100 for JPY / THB / KRW
    "tt_buy",          # TT BUY   <- the Rule 115 / Rule 206 rate for USD
    "tt_sell",
    "bill_buy",
    "bill_sell",
    "card_buy",
    "card_sell",
    "cn_buy",
    "cn_sell",         # currency notes
    "captured_utc",    # when our job downloaded the PDF
    "source_url",
]

# SBI quotes these three in terms of 100 foreign-currency units.
HUNDRED_UNIT_CURRENCIES = {"JPY", "THB", "KRW"}

CURRENCY_NAMES = {
    "AED": "UAE Dirham", "AUD": "Australian Dollar", "BDT": "Bangladeshi Taka",
    "BHD": "Bahraini Dinar", "CAD": "Canadian Dollar", "CHF": "Swiss Franc",
    "CNY": "Chinese Yuan", "DKK": "Danish Kroner", "EUR": "Euro",
    "GBP": "Great Britain Pound", "HKD": "Hong Kong Dollar", "JPY": "Japanese Yen",
    "KES": "Kenyan Shilling", "KRW": "Korean Won", "KWD": "Kuwaiti Dinar",
    "LKR": "Sri Lankan Rupee", "MYR": "Malaysian Ringgit", "NOK": "Norwegian Kroner",
    "NZD": "New Zealand Dollar", "OMR": "Omani Riyal", "PKR": "Pakistani Rupee",
    "QAR": "Qatari Rial", "RUB": "Ruble", "SAR": "Saudi Arabian Riyal",
    "SEK": "Swedish Krona", "SGD": "Singapore Dollar", "THB": "Thai Baht",
    "TRY": "Turkish Lira", "USD": "United States Dollar", "ZAR": "South African Rand",
}


class ParseError(RuntimeError):
    pass


@dataclass
class RateCard:
    date: dt.date
    time: str                             # "HH:MM" IST, 24h
    rates: dict[str, list[float | None]]  # code -> [tt_buy, tt_sell, bill_buy, ...]
    source_url: str = ""
    pdf_path: Path | None = None
    warnings: list[str] = field(default_factory=list)


# --------------------------------------------------------------------------- #
# Download
# --------------------------------------------------------------------------- #
def download_pdf(url: str | None = None, timeout: int = 60) -> tuple[bytes, str]:
    """Download the SBI rate card PDF, trying the fallback host on failure."""
    candidates = [url] if url else [PRIMARY_URL, FALLBACK_URL]
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
            "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
        ),
        "Accept": "application/pdf,*/*",
    }
    last_error: Exception | None = None
    for candidate in candidates:
        try:
            resp = requests.get(candidate, headers=headers, timeout=timeout)
            resp.raise_for_status()
            blob = resp.content
            if not blob.startswith(b"%PDF"):
                raise ParseError(f"{candidate} did not return a PDF (got {blob[:16]!r})")
            if len(blob) < 5_000:
                raise ParseError(f"{candidate} returned an implausibly small PDF ({len(blob)} bytes)")
            return blob, candidate
        except Exception as exc:  # noqa: BLE001 - fall through to next host
            last_error = exc
            print(f"  ! {candidate}: {exc}", file=sys.stderr)
    raise RuntimeError(f"Could not download the SBI rate card PDF: {last_error}")


COLUMN_LABELS = {
    "TT BUY": 0, "TT SELL": 1, "BILL BUY": 2, "BILL SELL": 3,
    "FOREX TRAVEL CARD BUY": 4, "FOREX TRAVEL CARD SELL": 5,
    "CN BUY": 6, "CN SELL": 7,
}


def _clean_cell(value) -> str:
    return (value or "").replace("\n", " ").strip()


def _num_cell(cell: str) -> float | None:
    cell = cell.replace(",", "").strip()
    return float(cell) if _NUM_FULL.match(cell) else None


def table_rows(blob: bytes) -> list[tuple[str, list[float | None]]]:
    """Read the card through its own table, mapping values by header labels.

    This is the primary reader: SBI prints a labelled table (TT BUY ... CN SELL),
    so locating each column by its header text is immune both to blank cells and
    to columns of differing widths, which x-position clustering can merge or split.
    """
    try:
        import pdfplumber
    except ImportError as exc:  # pragma: no cover
        raise RuntimeError("pdfplumber is required (pip install pdfplumber)") from exc

    rows: list[tuple[str, list[float | None]]] = []
    with pdfplumber.open(io.BytesIO(blob)) as pdf:
        for page in pdf.pages:
            for table in page.extract_tables() or []:
                header_at, cols = None, {}
                for i, row in enumerate(table):
                    cells = [_clean_cell(c).upper() for c in row]
                    if "TT BUY" in cells and "CN SELL" in cells:
                        header_at = i
                        cols = {COLUMN_LABELS[c]: j for j, c in enumerate(cells)
                                if c in COLUMN_LABELS}
                        break
                if header_at is None or len(cols) != 8:
                    continue

                for row in table[header_at + 1:]:
                    cells = [_clean_cell(c) for c in row]
                    code = None
                    for cell in cells:
                        m = re.fullmatch(r"([A-Z]{3})\s*/\s*INR", cell, re.I)
                        if m:
                            code = m.group(1).upper()
                            break
                    if not code:
                        continue
                    values: list[float | None] = []
                    for idx in range(8):
                        j = cols[idx]
                        values.append(_num_cell(cells[j]) if j < len(cells) else None)
                    if all(v is None for v in values):
                        continue
                    rows.append((code, values))
    return rows


def _cluster_positions(values: list[float], gap: float = 18.0) -> list[float]:
    """Group sorted x positions into columns, returning each column's centre."""
    if not values:
        return []
    groups: list[list[float]] = [[values[0]]]
    for v in values[1:]:
        if v - groups[-1][-1] > gap:
            groups.append([v])
        else:
            groups[-1].append(v)
    return [sum(g) / len(g) for g in groups]


def pdf_rows(blob: bytes) -> list[tuple[str, list[float | None]]]:
    """Extract currency rows by x position, so a blank cell stays blank.

    SBI's card has eight rate columns. Reading numbers in text order cannot tell
    an empty cell from a shifted one (e.g. a blank CN SELL makes CN BUY look
    like CN SELL), so we take each number's x coordinate, cluster those
    coordinates into the sheet's eight columns, and assign every number to the
    column it was printed in. A column with no number on that line is None.
    """
    try:
        import pdfplumber
    except ImportError as exc:  # pragma: no cover
        raise RuntimeError("pdfplumber is required (pip install pdfplumber)") from exc

    rows: list[tuple[str, list[float | None]]] = []
    with pdfplumber.open(io.BytesIO(blob)) as pdf:
        for page in pdf.pages:
            words = page.extract_words(keep_blank_chars=False)
            if not words:
                continue

            # ---- group words into printed lines ---------------------------
            lines: dict[int, list[dict]] = {}
            for w in words:
                lines.setdefault(round(w["top"] / 3), []).append(w)

            parsed: list[tuple[str, list[tuple[float, float]]]] = []
            for key in sorted(lines):
                ws = sorted(lines[key], key=lambda w: w["x0"])
                code = None
                nums: list[tuple[float, float]] = []
                for w in ws:
                    text = w["text"].strip()
                    m = re.fullmatch(r"([A-Z]{3})\s*/\s*INR", text, re.I)
                    if m:
                        code = m.group(1).upper()
                        nums = []          # numbers before the code are labels
                        continue
                    if code and _NUM_FULL.match(text):
                        nums.append((w["x1"], float(text)))   # right edge: right-aligned
                if code and nums:
                    parsed.append((code, nums))

            if not parsed:
                continue

            # ---- calibrate the eight columns from every number on the page
            centres = _cluster_positions(sorted(x for _, nums in parsed for x, _ in nums))
            if len(centres) != 8:
                # Fall back to the header-independent case: fill in order.
                for code, nums in parsed:
                    rows.append((code, [v for _, v in nums][:8]))
                continue

            for code, nums in parsed:
                slots: list[float | None] = [None] * 8
                for x, value in nums:
                    idx = min(range(8), key=lambda i: abs(centres[i] - x))
                    if slots[idx] is None:
                        slots[idx] = value
                rows.append((code, slots))
    return rows


def pdf_to_text(blob: bytes) -> str:
    """Fallback: plain text of the card (used when x-position reading fails)."""
    try:
        import pdfplumber
    except ImportError as exc:  # pragma: no cover
        raise RuntimeError("pdfplumber is required (pip install pdfplumber)") from exc

    chunks: list[str] = []
    with pdfplumber.open(io.BytesIO(blob)) as pdf:
        for page in pdf.pages:
            chunks.append(page.extract_text() or "")
    return "\n".join(chunks)


# --------------------------------------------------------------------------- #
# Parse
# --------------------------------------------------------------------------- #
_NUM = r"-?\d+(?:\.\d+)?"
_NUM_FULL = re.compile(rf"^{_NUM}$")


def _score(values: list[float | None]) -> float:
    """Prefer the more fully populated row when a currency is listed twice."""
    present = [v for v in values if v is not None]
    return len(present) * 1000 + sum(present)


def _parse_pipe_row(line: str) -> tuple[str, list[float | None]] | None:
    """Parse 'UNITED STATES DOLLAR||USD/INR|92|92.85|...' keeping blanks in place."""
    cells = [c.strip() for c in line.split("|")]
    idx = next((i for i, c in enumerate(cells) if re.fullmatch(r"[A-Z]{3}\s*/\s*INR", c, re.I)), None)
    if idx is None:
        return None
    code = re.sub(r"\s*/\s*INR", "", cells[idx], flags=re.I).upper()
    values: list[float | None] = []
    for cell in cells[idx + 1:]:
        if not cell:
            values.append(None)
        elif _NUM_FULL.match(cell):
            values.append(float(cell))
        else:
            break          # first non-numeric, non-empty cell ends the row
    while values and values[-1] is None:
        values.pop()
    if len(values) < 8:
        values.extend([None] * (8 - len(values)))
    return code, values[:8]


def _parse_text_row(line: str) -> tuple[str, list[float | None]] | None:
    """Parse 'UNITED STATES DOLLAR USD/INR 92 92.85 ...' (blank trailing cells lost)."""
    m = re.search(r"\b([A-Z]{3})\s*/\s*INR\b((?:\s+" + _NUM + r")+)", line, re.I)
    if not m:
        return None
    values = [float(v) for v in re.findall(_NUM, m.group(2))]
    if len(values) > 8:
        return None
    values.extend([None] * (8 - len(values)))
    return m.group(1).upper(), values


def parse_text(text: str, positional: list[tuple[str, list]] | None = None) -> RateCard:
    """Parse the SBI rate-card text into a RateCard.

    `positional` carries rows already resolved by x coordinate (see pdf_rows);
    when present they win, because they preserve blank cells exactly.
    """
    flat = re.sub(r"[ \t]+", " ", text)
    delimited = "|" in text

    # ---- header: date ------------------------------------------------------
    m = re.search(r"Date\D{0,6}(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})", flat, re.I)
    if not m:
        raise ParseError("Could not find the 'Date' stamp in the SBI sheet")
    d, mo, y = (int(x) for x in m.groups())
    if y < 100:
        y += 2000
    try:
        card_date = dt.date(y, mo, d)
    except ValueError as exc:
        raise ParseError(f"Invalid date {d}-{mo}-{y} in SBI sheet") from exc

    # ---- header: time ------------------------------------------------------
    card_time = "00:00"
    mt = re.search(r"Time\D{0,6}(\d{1,2}):(\d{2})\s*([AaPp])?\.?[Mm]?\.?", flat, re.I)
    if mt:
        hh, mm = int(mt.group(1)), int(mt.group(2))
        ampm = (mt.group(3) or "").upper()
        if ampm == "P" and hh < 12:
            hh += 12
        elif ampm == "A" and hh == 12:
            hh = 0
        if 0 <= hh <= 23 and 0 <= mm <= 59:
            card_time = f"{hh:02d}:{mm:02d}"

    # ---- currency rows -----------------------------------------------------
    rates: dict[str, list[float | None]] = {}

    for code, values in (positional or []):
        code = code.upper()
        vals = list(values)[:8] + [None] * (8 - len(values))
        if all(v is None for v in vals):
            continue
        if code not in rates or _score(vals) > _score(rates[code]):
            rates[code] = vals

    for raw_line in ([] if positional else text.splitlines()):
        line = raw_line.strip()
        if "INR" not in line.upper():
            continue
        parsed = _parse_pipe_row(line) if delimited else _parse_text_row(line)
        if not parsed:
            continue
        code, values = parsed
        if len(values) != 8 or all(v is None for v in values):
            continue
        if code not in rates or _score(values) > _score(rates[code]):
            # Keep the populated row when a currency appears twice (0-filled duplicates).
            rates[code] = values

    if "USD" not in rates:
        raise ParseError("USD/INR row not found — SBI may have changed the sheet layout")
    if len(rates) < 15:
        raise ParseError(f"Only {len(rates)} currency rows parsed; expected ~30")

    tt_buy = rates["USD"][0]
    if tt_buy is None or not 40 <= tt_buy <= 150:
        raise ParseError(f"USD TT BUY {tt_buy} looks wrong; refusing to record it")

    card = RateCard(date=card_date, time=card_time, rates=rates)

    today = dt.date.today()
    if card_date > today + dt.timedelta(days=1):
        card.warnings.append(f"PDF is dated in the future ({card_date}); check the source")
    if card_date < today - dt.timedelta(days=10):
        card.warnings.append(
            f"PDF is dated {card_date}, {(today - card_date).days} days ago — "
            "SBI may not have refreshed it (weekend/holiday, or the link changed)."
        )
    return card


def inspect_pdf(blob: bytes, source: str = "") -> int:
    """Diagnostics: how many rate columns the PDF has and where they sit."""
    import pdfplumber

    with pdfplumber.open(io.BytesIO(blob)) as pdf:
        page = pdf.pages[0]
        print(f"pages: {len(pdf.pages)} | size: {page.width:.0f}x{page.height:.0f}")
        print(f"source: {source}")

        words = page.extract_words(keep_blank_chars=False)
        probe = re.search(r"Date\D{0,6}(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})",
                          page.extract_text() or "", re.I)
        print(f"detected date stamp: {probe.groups() if probe else 'NOT FOUND'}")

        # header labels present?
        header_words = [w["text"] for w in words if w["text"].upper() in
                        ("TT", "BUY", "SELL", "BILL", "CN", "FOREX", "CARD", "TRAVEL")]
        print(f"header-ish words found: {len(header_words)}")

        # tables
        tables = page.extract_tables() or []
        print(f"tables: {len(tables)}")
        for ti, table in enumerate(tables):
            widths = sorted({len(r) for r in table})
            print(f"  table {ti}: {len(table)} rows, column counts {widths}")
            for row in table[:3]:
                print("   ", [(c or "").replace("\n", " ").strip() for c in row])

        # x-position clusters
        rows = pdf_rows(blob)
        all_x = []
        with pdfplumber.open(io.BytesIO(blob)) as pdf2:
            for pg in pdf2.pages:
                for w in pg.extract_words():
                    if _NUM_FULL.match(w["text"].strip()):
                        all_x.append(round(w["x1"], 1))
        centres = _cluster_positions(sorted(all_x))
        print(f"numeric x-right-edge clusters: {len(centres)} -> "
              f"{[round(c, 1) for c in centres]}")
        table = table_rows(blob)
        print(f"table reader rows: {len(table)}")
        for code in ("USD", "EUR", "BDT", "THB", "KRW", "ZAR"):
            hit = next((v for c, v in table if c == code), None)
            print(f"  table {code}: {hit}")
        print(f"x-position rows: {len(rows)}")
        missing_t = sorted({c for c, _ in table} - {c for c, _ in rows})
        print(f"currencies only the table reader found: {missing_t}")
        for code in ("USD", "EUR", "BDT"):
            for c, vals in rows:
                if c == code:
                    print(f"  {code}: {vals}")
                    break
    return 0


def fetch(dry_run: bool = False, pdf_path: str | None = None, url: str | None = None) -> RateCard:
    if pdf_path:
        blob = Path(pdf_path).read_bytes()
        source = f"file://{Path(pdf_path).resolve()}"
    else:
        blob, source = download_pdf(url)

    # Reader order: the labelled table is authoritative; x positions and plain
    # text are progressively weaker fallbacks if SBI changes the document.
    positional: list[tuple[str, list]] | None = None
    for reader, label in ((table_rows, "table"), (pdf_rows, "x-position")):
        try:
            got = reader(blob)
        except Exception as exc:  # noqa: BLE001
            print(f"  ! {label} reader failed ({exc})", file=sys.stderr)
            continue
        if len(got) >= 15:
            positional = got
            break

    card = parse_text(pdf_to_text(blob), positional=positional)
    card.source_url = source

    if not dry_run:
        archive = pdf_path_for(card.date)
        archive.parent.mkdir(parents=True, exist_ok=True)
        archive.write_bytes(blob)
        card.pdf_path = archive
    return card


# --------------------------------------------------------------------------- #
# Storage
# --------------------------------------------------------------------------- #
def load_history() -> list[dict]:
    if not CSV_PATH.exists():
        return []
    with CSV_PATH.open(newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def _fmt(value: float | None) -> str:
    # repr() preserves the published digits; ":g" rounds to 6 significant figures.
    return "" if value is None else repr(float(value)).removesuffix(".0")


def append_history(card: RateCard) -> int:
    """Append currencies not yet stored for this (date, time). Returns rows added."""
    history = load_history()
    seen = {(r["card_date"], r["card_time"], r["currency"]) for r in history}

    captured = dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat()
    new_rows = []
    for code in sorted(card.rates):
        if (card.date.isoformat(), card.time, code) in seen:
            continue
        v = card.rates[code]
        new_rows.append(
            {
                "card_date": card.date.isoformat(),
                "card_time": card.time,
                "currency": code,
                "unit": 100 if code in HUNDRED_UNIT_CURRENCIES else 1,
                "tt_buy": _fmt(v[0]),
                "tt_sell": _fmt(v[1]),
                "bill_buy": _fmt(v[2]),
                "bill_sell": _fmt(v[3]),
                "card_buy": _fmt(v[4]),
                "card_sell": _fmt(v[5]),
                "cn_buy": _fmt(v[6]),
                "cn_sell": _fmt(v[7]),
                "captured_utc": captured,
                "source_url": card.source_url,
            }
        )
    if not new_rows:
        return 0

    CSV_PATH.parent.mkdir(parents=True, exist_ok=True)
    write_header = not CSV_PATH.exists() or CSV_PATH.stat().st_size == 0
    with CSV_PATH.open("a", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=CSV_COLUMNS)
        if write_header:
            writer.writeheader()
        writer.writerows(new_rows)
    return len(new_rows)


def _f(value: str) -> float | None:
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def _as_datetime(row: dict) -> dt.datetime | str:
    """DATE column: date + the time SBI stamped, matching the workbook's style."""
    try:
        d = dt.date.fromisoformat(row["card_date"])
        h, m = (int(x) for x in row["card_time"].split(":"))
        return dt.datetime(d.year, d.month, d.day, h, m)
    except Exception:  # noqa: BLE001
        return row.get("card_date", "")


COLUMNS = [
    "DATE", "CARD TIME", "TT BUY", "TT SELL", "BILL BUY", "BILL SELL",
    "FOREX TRAVEL CARD BUY", "FOREX TRAVEL CARD SELL", "CN BUY", "CN SELL",
]


def _write_currency_workbook(code: str, rows: list[dict], *, unit: int) -> Path:
    """Write data/SBI-TT-rate/<CODE>.xlsx for one currency."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    name = CURRENCY_NAMES.get(code, code)
    scale = " (per 100 units)" if unit == 100 else ""

    wb = Workbook()
    bold = Font(bold=True)
    header_fill = PatternFill("solid", fgColor="DDEBF7")
    ws = wb.active
    ws.title = code
    ws.append(COLUMNS)
    for r in rows:
        ws.append([
            _as_datetime(r), r["card_time"],
            _f(r["tt_buy"]), _f(r["tt_sell"]), _f(r["bill_buy"]), _f(r["bill_sell"]),
            _f(r["card_buy"]), _f(r["card_sell"]), _f(r["cn_buy"]), _f(r["cn_sell"]),
        ])

    for cell in ws["A"][1:]:
        cell.number_format = "DD-MM-YYYY HH:MM"
    for row in ws.iter_rows(min_row=2, min_col=3, max_col=10):
        for cell in row:
            cell.number_format = "0.0000"
    for i, w in enumerate([18, 10, 10, 10, 10, 10, 20, 20, 10, 10], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for col in range(1, len(COLUMNS) + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = bold
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{max(ws.max_row, 1)}"

    # ---- About sheet, so every file is self-describing ---------------------
    about = wb.create_sheet("About")
    for row in [
        ["Currency", f"{code} — {name}{scale}"],
        ["Source", "State Bank of India — FOREX CARD RATES"],
        ["Source URL", "https://sbi.bank.in/documents/16012/1400784/FOREX_CARD_RATES.pdf"],
        ["Rate scope", "Card rates for transactions between Rs. 10 lakhs and Rs. 20 lakhs"],
        ["Currency unit", "INR per 100 units (SBI quotes this currency per 100)" if unit == 100
                          else "INR per 1 unit"],
        ["Which rate for tax", "TT BUY — the Rule 115 / Rule 206 telegraphic-transfer buying rate"],
        ["Updates", "Daily on business days via .github/workflows/sbi-tt-rate.yml"],
        ["Rows", len(rows)],
        ["Range", f"{rows[0]['card_date']} to {rows[-1]['card_date']}" if rows
                  else "no data yet"],
        ["Weekends/holidays", "SBI publishes no card; use the latest earlier date (MATCH(...,1))"],
    ]:
        about.append(row)
    about.column_dimensions["A"].width = 20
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


def build_workbooks(history: list[dict] | None = None,
                    only: set[str] | None = None) -> list[Path]:
    """Rebuild one workbook per currency under data/SBI-TT-rate/.

    `only` limits the rebuild to those currencies (used for the currency that a
    particular card updated); with no argument every currency is rebuilt.
    """
    history = history if history is not None else load_history()
    history.sort(key=lambda r: (r["card_date"], r["card_time"], r["currency"]))

    by_currency: dict[str, list[dict]] = {}
    for row in history:
        by_currency.setdefault(row["currency"].upper(), []).append(row)

    stubs = sorted(by_currency)
    if only:
        # A currency we have never seen still gets an (empty) workbook stub.
        stubs = sorted(set(stubs) | {c.upper() for c in only})
        targets = [c for c in stubs if c in {x.upper() for x in only}]
    else:
        targets = stubs

    written = []
    for code in targets:
        rows = by_currency.get(code, [])
        unit = int(rows[0]["unit"]) if rows else (100 if code in HUNDRED_UNIT_CURRENCIES else 1)
        written.append(_write_currency_workbook(code, rows, unit=unit))
    return written


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Fetch SBI FOREX CARD RATES and store TT rates")
    ap.add_argument("--dry-run", action="store_true", help="parse but write nothing")
    ap.add_argument("--pdf", help="parse a local PDF instead of downloading")
    ap.add_argument("--url", help="override the SBI PDF URL")
    ap.add_argument("--inspect", action="store_true",
                    help="print how the live PDF's columns are detected, then exit")
    ap.add_argument("--rebuild", action="store_true",
                    help="rebuild every workbook in data/SBI-TT-rate from the CSV, no download")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args(argv)

    if args.inspect:
        blob, source = download_pdf(args.url)
        return inspect_pdf(blob, source=source)

    if args.rebuild:
        written = build_workbooks()
        print(f"Rebuilt {len(written)} workbooks in {HISTORY_DIR.relative_to(REPO_ROOT)}/")
        return 0

    card = fetch(dry_run=args.dry_run, pdf_path=args.pdf, url=args.url)

    usd = card.rates["USD"]
    print(f"SBI card: {card.date} {card.time} IST — {len(card.rates)} currencies")
    print(f"  USD TT BUY = {usd[0]:g}   TT SELL = {usd[1]:g}")
    for w in card.warnings:
        print(f"  warning: {w}", file=sys.stderr)

    if not args.dry_run and card.pdf_path:
        print(f"  PDF saved: {card.pdf_path.relative_to(REPO_ROOT)}")

    if args.dry_run:
        print("Dry run: nothing written.")
        return 0

    added = append_history(card)
    # Rebuild only the workbooks this card touched; falls back to the currency
    # already on record when the card brought no new rows.
    changed = {c for c in card.rates}
    build_workbooks(only=changed if added else set(card.rates))

    # Expose the card stamp to the workflow so the commit message can carry it.
    gh_output = os.environ.get("GITHUB_OUTPUT")
    if gh_output:
        with open(gh_output, "a", encoding="utf-8") as fh:
            fh.write(f"card_stamp={card.date} {card.time} IST\n")
            fh.write(f"rows_added={added}\n")

    if added:
        print(f"Added {added} rows to {CSV_PATH.relative_to(REPO_ROOT)}")
        print(f"Updated {len(card.rates)} currency workbooks in "
              f"{HISTORY_DIR.relative_to(REPO_ROOT)}/")
    else:
        print(f"Card {card.date} {card.time} already recorded — history unchanged.")
        print("Workbooks rewritten idempotently.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
