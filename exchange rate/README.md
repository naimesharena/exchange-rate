# RSU — daily rate and stock archives

This repository is the **data feed** for the calculation workbook: a daily archive
of the **SBI telegraphic-transfer (TT) rate** used to convert USD amounts into INR
for Indian tax purposes (Rule 115 / Rule 206), the matching **RBI / FBIL reference
rates**, and the **Nasdaq OHLCV history** behind the ticker sheets.

Statement PDFs and the capital-gains working papers are no longer kept here — they
remain in this repository's git history (everything up to commit `b6dfe22`) and can
be recovered with `git checkout b6dfe22 -- <path>`.

## Two rate sources, kept apart on purpose

| | **SBI TT rate** (`data/SBI-TT-rate/`) | **RBI reference rate** (`data/RBI-reference-rate/`) |
| --- | --- | --- |
| What it is | Card rate SBI actually quotes, with buy/sell sides | Once-a-day mid-rate |
| Cover | ~30 currencies | USD, GBP, EUR, JPY, AED, IDR, RUB |
| Published | Through the business day, revised intraday | ~13:30 IST, once per Mumbai business day |
| Used for | **Rule 115 / Rule 206** conversion of RSU, salary, dividends, capital gains | Ind AS 21, month-end revaluation, reference comparisons |
| Source | SBI `FOREX_CARD_RATES.pdf` | RBI Reference Rate Archive (numbers computed by FBIL) |

Rule 115 names the **SBI TT buying rate**, not the reference rate, so the SBI files
stay the ones for tax conversion. The reference rate is kept alongside for
book-closing and comparison.

### Repository layout

```
data/SBI-TT-rate/<CCC>.xlsx          31 workbooks, one per currency
data/RBI-reference-rate/<CCC>.xlsx    7 workbooks, one per currency
data/stock-history/US_Stock_History.xlsx  one workbook, one sheet per ticker
data/sbi_forex_card_rates.csv        tidy SBI history (source for the workbooks)
data/rbi_reference_rate.csv          tidy RBI history
data/stock_history.csv               tidy Nasdaq history
data/pdf/<YYYY>/<MM>/                archived source documents, one per date
```

The scripts under `scripts/` write these paths, and `tests/` covers the fetchers.
This project directory is `exchange rate/` within the repository; GitHub Actions
workflow files live at the repository root under `.github/workflows/` and commit
the updated CSVs, source documents, and Excel workbooks.

## SBI TT rate archive (automated, daily)

SBI publishes one **FOREX CARD RATES** PDF per business day at a stable URL:

<https://sbi.bank.in/documents/16012/1400784/FOREX_CARD_RATES.pdf>

It quotes eight rates per currency for a card covering transactions between
₹10 lakh and ₹20 lakh: TT buy, TT sell, bill buy, bill sell, forex-travel-card
buy/sell and currency-note (CN) buy/sell. **The TT BUY figure is the one Rule 115
uses to convert foreign salary, RSU perquisites, dividends and capital gains.**

### What gets produced

| Path | What it is |
| --- | --- |
| `data/SBI-TT-rate/<CCC>.xlsx` | **One workbook per currency** (31 files: `USD.xlsx`, `EUR.xlsx`, `GBP.xlsx`, …). Each has a `<CCC>` sheet and an `About` sheet |
| `data/pdf/<YYYY>/<MM>/<YYYY-MM-DD>.pdf` | The original SBI PDF, filed by year → month → card date |
| `data/sbi_forex_card_rates.csv` | Tidy history, one row per currency per card — the single source the workbooks are built from |

**Each currency workbook** has one row per rate card, in the same column layout as
the `exchangerate` sheet in `final Calculation sheet-2025-26- DEEPAK.xlsx`:

`DATE | CARD TIME | TT BUY | TT SELL | BILL BUY | BILL SELL | FOREX TRAVEL CARD BUY | FOREX TRAVEL CARD SELL | CN BUY | CN SELL`

`DATE` carries the card date plus the IST time SBI stamped on it, so an intraday
revision appears as a second row rather than overwriting the morning one. The
`About` sheet in each file records the currency, its unit, the source URL and the
date range covered.

SBI quotes **JPY, THB and KRW per 100 units** — the CSV marks these `unit = 100`
and their workbook notes it. For those, INR = amount × TT BUY ÷ 100.

### How history accumulates (important)

**SBI publishes one PDF and overwrites it every business day — there is no archive.**
So the daily job can only ever capture *today's* card; any day it does not run is
gone from the source permanently.

That is why the history is stored by **appending**, never rewriting: a run adds a row
per currency for the new `(card date, card time)` and leaves every earlier row
untouched. `data/SBI-TT-rate/USD.xlsx` therefore grows one row per business day and
is never rebuilt as a single-date sheet.

The years before the feed existed are seeded from the `exchangerate` sheet of
`final Calculation sheet-2025-26- DEEPAK.xlsx`, which is the surviving record of
those cards:

```bash
python scripts/seed_sbi_history.py --check   # report only
python scripts/seed_sbi_history.py           # seed, then rebuild the workbooks
```

It imports **2,536 USD rows, 2016-01-01 → 2026-06-23** — 1,581 with the full eight
rates and 955 carrying TT BUY only, exactly as the sheet has them. Blank cells stay
blank (a printed `0` is read as "not quoted", never stored as a zero rate), and only
days *older than the earliest row the feed already holds* are taken, so a genuine
capture from SBI's own PDF always outranks a transcription and re-running is a no-op.
Seeded rows carry `source_url=workbook:<file>#exchangerate`.

### Merging a folder of per-currency CSVs

The same job can be done from a folder of one file per currency
(`SBI_REFERENCE_RATES_USD.csv`, …) with the sheet's nine columns and a
`DD/MM/YYYY H.MM` date:

```bash
python scripts/import_sbi_folder.py --dir "path/to/folder" --check   # verify only
python scripts/import_sbi_folder.py --dir "path/to/folder"
```

The importer **verifies before it writes**: every `(date, time, currency)` that the
folder shares with the feed must agree on all eight rates, and the import is refused
outright if any disagree. It then adds only keys the feed lacks, so it is safe to run
repeatedly.

Two rules protect lookups:

* a printed `0` means SBI did not quote that column — it is stored blank, never as a
  rate of zero;
* a row where **all eight** rates are unquoted is not stored at all, because a
  date lookup would otherwise land on a row with nothing in it.

31 currencies are covered, `IDR` included — SBI only began quoting it in September
2025, so its workbook is naturally shorter.

**PDF folders** keep one file per card date, so the tree fills in naturally:

```
data/pdf/
├── 2026/
│   ├── 11/
│   │   └── 2026-11-13.pdf
│   └── 12/
│       └── 2026-12-11.pdf
```

A second card on the same date replaces that day's PDF (the latest revision of the
day is the one worth keeping as proof); every earlier date is preserved.

### How it runs

`.github/workflows/sbi-tt-rate.yml` runs on GitHub Actions:

* **Weekdays 05:00 UTC (10:30 IST)** — SBI's first card of the day.
* **Weekdays 11:30 UTC (17:00 IST)** — picks up a later in-day revision.
* **Manual** — *Actions → SBI TT rate (daily) → Run workflow*.

Each run downloads the PDF, parses the date/time stamped *inside* the file, archives
the PDF under `data/pdf/<YYYY>/<MM>/`, appends unseen rows to the CSV, rewrites the
workbooks for the currencies on that card, and commits everything back.

Notes:

* Runs are **idempotent** — rows are keyed on `(card_date, card_time, currency)`,
  so re-running, or running twice before SBI updates, adds nothing.
* SBI publishes **no card on weekends or bank holidays**. For a date with no card,
  use the most recent earlier date in the archive and record which date you used.
* If the PDF is more than 10 days old, the job prints a warning — that usually means
  a weekend/holiday stretch or that SBI moved the document link.
* Scheduled workflows only run from the **default branch**, so the daily job starts
  once this workflow is merged into `main`.

### Running it locally

```bash
python -m venv .venv && .venv/bin/pip install -r scripts/requirements-dev.txt

python scripts/fetch_sbi_tt_rate.py                  # fetch, append, update workbooks
python scripts/fetch_sbi_tt_rate.py --dry-run        # parse and print, write nothing
python scripts/fetch_sbi_tt_rate.py --pdf card.pdf   # parse a saved PDF
python scripts/fetch_sbi_tt_rate.py --rebuild        # regenerate all workbooks from the CSV

python -m pytest tests -q                      # parser tests (SBI and RBI)
```

The parser refuses to record a card it does not trust: no `USD/INR` row, fewer than
15 currencies, or a USD TT BUY outside 40–150 raises an error instead of writing
bad data. GitHub Actions runs the tests before every update.

#### How the PDF is read

SBI prints a labelled table (TT BUY … CN SELL) inside the PDF, so the parser locates
each of the eight rate columns **by its header label** and reads every currency row
through that mapping. This keeps all eight columns correctly aligned — critically
**CN SELL**, the right-most column, which text-order extraction silently loses when a
cell is blank or when column widths differ. Two weaker readers (x-position
clustering, then plain text) act as fallbacks if SBI ever changes the document, and
`--inspect` prints what each one extracts from the live PDF:

```bash
python scripts/fetch_sbi_tt_rate.py --inspect
```

Regression tests in `tests/test_parse.py` cover a filled CN SELL, a blank CN SELL
(it must stay blank rather than shifting into CN BUY), and an eight-column check
across every currency.

## RBI reference rate archive (automated, daily)

`.github/workflows/rbi-reference-rate.yml` runs weekdays at **15:00 IST (09:30 UTC)**, after the reference rate is usually published. It reads the official archive:

<https://www.rbi.org.in/Scripts/ReferenceRateArchive.aspx>

Since 10 July 2018 the reference rate is computed by **FBIL** and republished by
the RBI in that archive, so the "RBI" and "FBIL" reference rate are the same
published figures. The archive is an ASP.NET form, so the script fetches a fresh
`__VIEWSTATE`, POSTs the date range with every currency selected, and parses the
resulting table — mapping each column by its header label, which is where the
quoted unit comes from (**JPY per 100**, **IDR per 10,000**).

| Path | What it is |
| --- | --- |
| `data/RBI-reference-rate/<CCC>.xlsx` | One workbook per currency: `DATE`, `RBI REFERENCE RATE`, `UNIT (FC)`, `RATE PER 1 FC` |
| `data/rbi_reference_rate.csv` | Tidy history, one row per currency per day, with a `source` column (`rbi` or `nse`) |
| `data/pdf/<YYYY>/<MM>/rbi-<date>.html` | The official archive page for that date, kept as proof |

The `RATE PER 1 FC` column normalises the quoted unit to a single unit, so JPY is
usable directly without dividing by 100 by hand. Rows are idempotent on
`(rate_date, currency)`, and the workbooks carry an `About` sheet that states
plainly that this is **not** the Rule 115 rate.

```bash
python scripts/fetch_rbi_reference_rate.py                 # catch up 30 days
python scripts/fetch_rbi_reference_rate.py --days 45       # wider window
python scripts/fetch_rbi_reference_rate.py --backfill --from 2026-01-01
python scripts/fetch_rbi_reference_rate.py --rebuild       # offline, from the CSV
```

### Coverage

| | |
| --- | --- |
| Range stored | **1998-08-25 → present** — no gaps |
| USD business days | **5,938** (2018–2022 portion comes from NSE) |
| Total rows | **27,600+** |
| Provenance | `source` column: `rbi` for the archive, `nse` for the 2018–2022 fill |

### Filling the 2018–2022 gap from NSE

RBI's archive returns *"No results found"* for **2018-07-25 → 2022-04-11**, but
FBIL published rates throughout and NSE republishes them as its
**"Reference rate-FBIL"** report:

```bash
python scripts/fetch_nse_gap.py --dry-run    # report only
python scripts/fetch_nse_gap.py              # import the whole gap
```

NSE's endpoint (`/api/historicalOR/rbi-reference-rate-stats`) caps a response at
**70 rows**, so the script fetches **monthly** windows and stitches them
together. NSE's USD figures are identical to RBI's on overlapping dates, which is
what makes the fill trustworthy — and the script proves it rather than assuming:

* **Overlap check** — where RBI and NSE both cover a date, the values are compared
  and an import that disagrees entirely is refused.
* **Outlier guard** — impossible day-to-day jumps are dropped and reported. NSE
  does carry corrupt rows: `03-Jan-2022` reads **82.8375** against a true ~74.5,
  and those are caught. The comparison is chronological, seeded from the rate
  *before* the gap, not the newest stored value.
* **Duplicate-day guard** — NSE copies rows forward (`30-Dec-2019` and
  `31-Dec-2019` return identical figures for all four currencies, and a
  **Sunday**, `2021-10-10`, appears with data). A day repeating every rate is a
  copy artefact and is dropped.
* **Provenance** — each imported row records `source=nse`, so any figure can be
  traced to the publisher that supplied it.

Note: AED, IDR and RUB were only added to the RBI table in 2026, so those
three start there; both sources are silent on them before that.

RBI publishes on Mumbai business days only, so there is no weekend or holiday
value — use the most recent earlier date, as with SBI. If the archive's newest
rate is more than a week old the job prints a warning, since RBI occasionally
publishes late.

### Backfill

```bash
python scripts/fetch_rbi_reference_rate.py --backfill-all              # 1998 → today
python scripts/fetch_rbi_reference_rate.py --backfill --from 2026-01-01
python scripts/fetch_rbi_reference_rate.py --backfill-all --no-resume  # refetch everything
```

A single 24-year POST times out at the RBI end, so `--backfill-all` walks the
archive one calendar year per request (≈4.5 s each) and **resumes**: a year that
already holds a reasonable number of days is skipped, so an interrupted run can
simply be started again. Missing years are retried three times with backoff.

The USD sanity check accepts **20–200** on purpose: the archive reaches back to
1998, when the rupee traded near 40/USD (39.41 on 31 December 2007). A narrower
band would wrongly reject genuine history.

### Using the rates in your calculation sheet

Point a lookup at the per-currency workbook — for example the USD TT BUY rate on a
given date:

```excel
=INDEX('/path/data/SBI-TT-rate/USD.xlsx'!C:C,
       MATCH(DATE(2026,5,31), '/path/data/SBI-TT-rate/USD.xlsx'!A:A, 1))
```

`MATCH(...,1)` finds the latest card on or before the date, which is the correct
Rule 115 step-back when the target date falls on a weekend or holiday. Swap `USD`
for `EUR`, `GBP`, … and the workbook name follows the currency.

## US stock history from Nasdaq (automated, daily)

Nasdaq publishes the daily OHLCV table used by the ticker sheets in
`final Calculation sheet-2025-26- DEEPAK.xlsx`. The feed for the same 15 tickers
and the same column order is now archived here too.

| Path | What it is |
| --- | --- |
| `data/stock_history.csv` | Tidy history, one row per ticker per trading day (`ticker, date, close, volume, open, high, low, captured_utc, source_url`) — 39,076 rows, the single source the workbook is built from |
| `data/stock-history/US_Stock_History.xlsx` | **One workbook, one sheet per ticker** (15 sheets + `About`) |

Each ticker sheet carries exactly the columns of your workbook:

`Date | Close/Last | Volume | Open | High | Low`

Prices keep Nasdaq's own four decimals, `Volume` is written as an integer with
thousands separators, dates are `DD-MM-YYYY`, and the header row is frozen and
filtered — so a sheet can be copied straight into the calculation workbook.

Source: `https://api.nasdaq.com/api/quote/<SYMBOL>/historical` (the feed behind
nasdaq.com/market-activity). `SOXX` is requested with `assetclass=etf`; the rest
as stocks. A day with no trading has no row — step back to the prior close, don't
interpolate.

### Coverage — read this before relying on old prices

**Nasdaq's endpoint serves about ten years: 2,514 trading days per ticker.** It
silently returns an empty table for anything older, whatever date range is asked
for, so Nasdaq itself starts at **2016-12-12**.

The years before that are imported from your own calculation workbook, which
already held them (see below), so the sheets now reach back to:

| Tickers | From |
| --- | --- |
| INTC, AMD, MSFT, AVGO, NVDA, AAPL, QCOM, SNPS | **2015-06/08** — the earliest row your workbook has |
| SOXX, MU, AMZN, META, ADBE | **2016-06/07** |
| SNDK | **2025-02-13** — its relisting; there is nothing older |
| GOOGL | **2016-12-12** — see the caveat |

### Importing the pre-Nasdaq years

`scripts/import_workbook_history.py` copies the older rows out of
`final Calculation sheet-2025-26- DEEPAK.xlsx` — but only after proving, ticker by
ticker, that the sheet really is the same Nasdaq series. Over the whole overlap
with the archive it computes the price ratio *sheet ÷ Nasdaq*:

* **ratio exactly 1** — same series, the older rows are taken as they are
  (12 tickers match to the digit across ~2,395 shared days);
* **ratio a constant k** — the sheet predates a split, so it holds as-traded
  prices: divide prices by *k* and multiply volume by *k*, then check the overlap
  matches before importing. `SOXX` is **3×** (3-for-1 on 2024-03-07) and `SNDK`
  is **8×** (8-for-1 effective 2026-11-20, after the sheet's last row);
* **ratio that drifts** — not the same series; import nothing.

Only rows **older than the earliest row already stored** are written, and the
archive rows are never edited, so running it twice is a no-op. Imported rows carry
`source_url = workbook:<file>#<ticker>` so their origin stays visible; Nasdaq
remains the authority for every day it serves.

```bash
python scripts/import_workbook_history.py --check   # verify and report, write nothing
python scripts/import_workbook_history.py           # import, then rebuild Excel
```

**GOOGL is deliberately excluded.** Its sheet drifts against Nasdaq — 0.977 in
2016 rising to 1.000 in 2026, with volumes about 15% lower throughout — so it is a
different series, not a split, and merging the two would produce a step in the
history. Its sheet starts 2016-12-12, which Nasdaq already covers.

### How it runs

`.github/workflows/stock-history.yml` runs at **22:30 UTC** after the 16:00 ET close, with a **02:30 UTC** second chance, then:

1. runs the test suite,
2. fetches the 15 tickers (a short catch-up window by default),
3. appends only days not already stored, per ticker,
4. rebuilds `US_Stock_History.xlsx`, and
5. commits both files — and only if something actually changed.

The job is also `workflow_dispatch`-able with a `backfill` switch.

### Running it locally

```bash
python scripts/fetch_stock_history.py                    # catch up the last 7 days
python scripts/fetch_stock_history.py --days 30
python scripts/fetch_stock_history.py --backfill         # as deep as Nasdaq goes
python scripts/fetch_stock_history.py --dry-run          # parse, write nothing
python scripts/fetch_stock_history.py --rebuild          # rebuild Excel from the CSV
python scripts/fetch_stock_history.py --tickers AMD NVDA --days 14
```

### Parallel Yahoo Finance archive

A separate `.github/workflows/yahoo-stock-history.yml` maintains a **parallel Yahoo Finance archive** for the same 15 tickers, independently of the Nasdaq fetch job. It is scheduled weekdays after the US close (03:15 UTC, Tuesday–Saturday) and can also be run manually. The two source archives remain separate, so you can compare series independently:

| Path | What it is |
| --- | --- |
| `data/yahoo_stock_history.csv` | Tidy Yahoo history, keyed by ticker and trading date |
| `data/yahoo-stock-history/US_Stock_History.xlsx` | Separate workbook, one ticker sheet plus `About`, in the same `Date | Close/Last | Volume | Open | High | Low` layout |

On its first run, `scripts/fetch_yahoo_stock_history.py` uses the `yfinance` client
(which handles Yahoo's session/cookie flow) to request all daily history Yahoo makes
available for each ticker. Scheduled runs refresh the available history from each
ticker's earliest stored date (including corrections/split adjustments), then rebuild
the workbook. The price columns use Yahoo's split-adjusted OHLC values;
`Adj Close` is intentionally not substituted for `Close/Last`, so dividends do not
silently change the comparison basis. Source coverage and listing dates vary by
symbol; "all history" means all rows Yahoo returns for that symbol.

```bash
python scripts/fetch_yahoo_stock_history.py             # full backfill or refresh all saved history
python scripts/fetch_yahoo_stock_history.py --days 14    # faster recent-window refresh
python scripts/fetch_yahoo_stock_history.py --from 2010-01-01
python scripts/fetch_yahoo_stock_history.py --rebuild    # workbook from Yahoo CSV, no download
```

#### Excel-only export

If you want just the workbook (no tidy CSV), `scripts/fetch_yahoo_stock_excel.py`
downloads Yahoo history and writes `data/yahoo-stock-history/US_Stock_History.xlsx`
directly — one sheet per ticker plus `About`, in the identical
`Date | Close/Last | Volume | Open | High | Low` layout as the Nasdaq workbook.
`.github/workflows/yahoo-stock-excel.yml` runs it whenever the workflow or the
export script changes on the working branch, and commits the workbook back to that
branch. If a run fails to fetch, the workflow commits
`data/yahoo-stock-history/export.log` so the failing symbols and reasons are
visible in the repo:

```bash
python scripts/fetch_yahoo_stock_excel.py                       # all 15 tickers, full history
python scripts/fetch_yahoo_stock_excel.py --tickers AMD,MSFT    # a subset
python scripts/fetch_yahoo_stock_excel.py --days 30             # recent window only
python scripts/fetch_yahoo_stock_excel.py --dry-run             # fetch and report, write nothing
```
