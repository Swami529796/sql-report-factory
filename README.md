# SQL Report Factory (Python + SQL)

Turns a folder of saved SQL queries and one short YAML file into a finished, formatted Excel month-end pack with a single command. Dates are worked out for you, values are bound safely, every query is timed and logged, and data checks flag numbers that do not add up before the pack is sent.

![Python](https://img.shields.io/badge/Python-3776AB?style=flat&logo=python&logoColor=white)
![SQL](https://img.shields.io/badge/SQL-parameterised-336791?style=flat)
![SQLite](https://img.shields.io/badge/SQLite-003B57?style=flat&logo=sqlite&logoColor=white)
![openpyxl](https://img.shields.io/badge/openpyxl-Excel%20output-217346?style=flat)
![YAML](https://img.shields.io/badge/YAML-report%20packs-CB171E?style=flat&logo=yaml&logoColor=white)
![Tests](https://img.shields.io/badge/tests-8%20passing-brightgreen?style=flat)
![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg?style=flat)

---

## The Problem

An analyst at a distributor keeps a folder of about eight SQL queries: sales by month, region against target, top customers, product mix, returns, aged receivables, year on year. Every month-end they:

- open each query and change the dates by hand (`'2026-10-01'` becomes `'2026-11-01'`, in three places)
- run it, copy the result and paste it into the right tab of last month's workbook
- fix the number formats, the totals, the colours and the chart ranges
- email the workbook to management

It takes most of a day. Worse, a date that was **not** changed raises no error: the query happily returns October's numbers inside the November pack, and nobody notices until a manager asks why the figure has not moved. And nothing checks that the returns on one tab agree with the credit notes on another.

## The Solution

```bash
python report_factory.py
```

The SQL stays in plain `.sql` files with named parameters such as `:period_start`. A YAML "report pack" says which queries go on which sheet and how each sheet should look. One command then:

1. **Works out the parameters.** `period: last_month` becomes `:period_start = 2026-11-01` and `:period_end = 2026-11-30` from the as-of date, so no date is ever typed into a query.
2. **Runs every query** with the values **bound** by the database driver (see [Why bind parameters](#why-bind-parameters-instead-of-pasting-values-into-the-sql)), timing each one.
3. **Runs the data checks** from the YAML: enough rows, no blanks, and totals that must agree across queries.
4. **Writes the workbook**: a cover sheet with a pass/fail banner, the parameters used, a linked table of contents and the check results; one formatted sheet per query; and a run log.

```mermaid
flowchart LR
    A[sql/*.sql<br>:named parameters] --> C
    B[packs/month_end.yaml<br>sheets, formats, checks] --> C
    P[--as-of / --param] --> R[Resolve parameters<br>last_month, fy_to_date...]
    R --> C[Run queries<br>values bound, timed]
    D[(SQLite<br>or SQL Server /<br>PostgreSQL)] --> C
    C --> K{Data checks}
    K -->|all pass| W[Excel pack<br>cover + sheets + run log]
    K -->|a check fails| F[Red banner on the cover<br>--strict: stop, no file]
```

## Sample Run

The bundled database is a made-up electrical goods distributor, Kaveri Electricals Distribution Pvt Ltd: 150 retailers in four regions, two years of invoices (December 2024 to November 2026), returns, credit notes and monthly targets. One data issue is planted on purpose (see below). The run reports November 2026:

```
SQL Report Factory: Month-end Sales Pack
  pack packs\month_end.yaml, as of 01-Dec-2026, database sqlite:///../data/distributor.db

Parameters
  as_of              01-Dec-2026    as-of date
  period_start       01-Nov-2026    pack: last_month
  period_end         30-Nov-2026    pack: last_month
  last_year_start    01-Nov-2025    pack: same_month_last_year
  last_year_end      30-Nov-2025    pack: same_month_last_year
  fytd_start         01-Apr-2026    pack: fy_to_date
  fytd_end           30-Nov-2026    pack: fy_to_date
  last_fytd_start    01-Apr-2025    pack: last_fy_to_date
  last_fytd_end      30-Nov-2025    pack: last_fy_to_date
  trend_start        01-Dec-2025    pack: last_12_months
  trend_end          30-Nov-2026    pack: last_12_months
  region             All            pack
  top_n              15             pack

Queries
  region_vs_target.sql               4 rows   0.004 s  OK
  monthly_sales_summary.sql         12 rows   0.014 s  OK
  top_customers.sql                 15 rows   0.004 s  OK
  product_mix.sql                    6 rows   0.002 s  OK
  returns_rate.sql                   6 rows   0.003 s  OK
  credit_note_exceptions.sql         1 row    0.001 s  OK
  aged_receivables.sql               4 rows   0.004 s  OK
  year_on_year.sql                   4 rows   0.017 s  OK

Checks: 14 passed, 2 failed
  FAILED  Returns: returned_value reconciles with region_vs_target.credit_notes
          returned_value Rs 56,472.62 vs Region vs Target credit_notes Rs 2,18,647.77: difference -Rs 1,62,175.15, over the Rs 1.00 tolerance
  FAILED  Credit Note Exceptions: no rows expected
          1 row returned

Workbook: output\month-end-sales-pack_2026-11.xlsx (8 report sheets + cover + run log)
Time taken: 0.3 s
```

### 1. The cover sheet says whether the pack is safe to send

![Cover sheet preview](images/cover_preview.png)

*A drawing of the cover sheet made from the workbook's own cells with matplotlib (Excel is not needed to make it). Long tables are shortened.*

**What this says:** the goods returned in November were worth Rs 56,472.62, but credit notes worth Rs 2,18,647.77 were issued for them. The Credit Note Exceptions sheet names the culprit:

| Credit Note No | Return Date | Customer Name | Region | Goods Value | Credit Value | Difference |
|---|---|---|---|---|---|---|
| CN/26-27/0073 | 12-Nov-2026 | Patel Enterprises | East | Rs 18,019.46 | Rs 1,80,194.60 | Rs 1,62,175.14 |

A credit note keyed with an extra zero. This is the issue planted in the sample data, and both checks caught it. The total differences (Rs 1,62,175.15 and Rs 1,62,175.14) differ by a paisa because one is the sum of rounded figures.

### 2. Region vs target, and why the check matters

![Region vs target](images/region_vs_target.png)

| Region | Target | Net Sales | Credit Notes | Net After Returns | Variance | Achievement |
|---|---|---|---|---|---|---|
| East | Rs 24,40,000 | Rs 22,72,432 | Rs 1,85,545 | Rs 20,86,887 | -Rs 3,53,113 | 85.5% |
| North | Rs 60,30,000 | Rs 57,22,097 | Rs 8,944 | Rs 57,13,153 | -Rs 3,16,847 | 94.8% |
| South | Rs 52,20,000 | Rs 51,38,626 | Rs 11,014 | Rs 51,27,612 | -Rs 92,388 | 98.2% |
| West | Rs 79,70,000 | Rs 80,95,733 | Rs 13,145 | Rs 80,82,588 | Rs 1,12,588 | 101.4% |
| **Total** | **Rs 2,16,60,000** | **Rs 2,12,28,888** | | | **-Rs 6,49,760** | **97.0%** |

**What this says:** only West met its November target. East looks worst at 85.5%, but Rs 1,62,175 of East's credit notes is the keying error. Corrected, East's net after returns would be Rs 22,49,062, about 92% of target: still short, but not by as much. Without the reconcile check, the wrong 85.5% would have gone to management.

In the workbook the variance column turns red when negative and achievement turns red below 95% and amber below 100%, using Excel's own conditional formatting, so the colours stay right if someone edits a number. Totals are live `=SUM()` formulas, and the chart is a native Excel chart, not a picture. Amounts use Indian digit grouping (Rs 2,16,60,000); checked by opening the file in Excel, which displays `Rs 24,40,000` and `-Rs 3,53,113`.

### 3. Monthly trend

![Monthly net sales](images/monthly_trend.png)

**What this says:** the sample business is seasonal. October (before Diwali) is the peak at Rs 2.79 crore; February is the low at Rs 1.76 crore. The `min_rows: 12` check on this sheet would fail if a month were missing from the data, for example when the pack is run for the first month of a new database (a test covers this).

### 4. Burst mode: one workbook per region

```bash
python report_factory.py --burst
```

```
Burst on region: 4 workbooks
  East            38 rows  2 check(s) FAILED      -> output\burst\month-end-sales-pack_East_2026-11.xlsx
      FAILED  Returns: returned_value Rs 23,370.26 vs Region vs Target credit_notes Rs 1,85,545.40: difference -Rs 1,62,175.14, over the Rs 1.00 tolerance
      FAILED  Credit Note Exceptions: 1 row returned
  North           42 rows  all checks passed      -> output\burst\month-end-sales-pack_North_2026-11.xlsx
  South           42 rows  all checks passed      -> output\burst\month-end-sales-pack_South_2026-11.xlsx
  West            42 rows  all checks passed      -> output\burst\month-end-sales-pack_West_2026-11.xlsx
Time taken: 1.4 s
```

The same pack runs once per region (the list comes from a query, so a new region is picked up automatically). The problem is now pinned to East: the other three regional managers can have their packs today.

### 5. --strict: stop before a bad pack can be sent

```bash
python report_factory.py --strict
```

```
Checks: 14 passed, 2 failed
  ...
STOPPED: 2 data check(s) failed; --strict, so no workbook was written
```

The exit code is 2, so a scheduled job can alert someone instead of emailing the file.

## Why bind parameters instead of pasting values into the SQL

The tempting way to fill in a date is string formatting: `sql.replace(":region", f"'{region}'")`. Two things go wrong:

| Value | Pasted into the SQL text | Bound by the driver |
|---|---|---|
| `D'Souza Electricals` | `WHERE name = 'D'Souza Electricals'`: the apostrophe ends the string early and the query fails | Matched exactly; no quoting needed |
| `'; DROP TABLE customers; --` | `WHERE region = ''; DROP TABLE customers; --'`: the value becomes a second command (SQL injection) | Just an odd region name that matches nothing |

With binding, the SQL text and the values travel to the database separately, so a value can never change what the query does. The tests run both of these values. The hostile one was also run against the sample pack:

```bash
python report_factory.py --param "region='; DROP TABLE customers; --"
```

The queries filtered by region found nothing for that "region" (the Returns sheet still listed its six categories, with zeros), the four `min_rows` checks failed as they should, and afterwards the customers table still held all 150 rows. As a second layer, SQLite databases are opened read-only.

## What It Handles

| Situation | What the tool does |
|---|---|
| Month-end dates | Keywords resolved from `--as-of` (default today): `last_month`, `month_to_date`, `same_month_last_year`, `fy_to_date`, `last_fy_to_date`, `fy`, `last_fy`, `last_12_months`; each also as `_start` / `_end` (`fy_start`, `last_month_end`) |
| Indian financial year | April to March. Run on 1 April 2026, the pack reports March, so `fy_start` is 1 April 2025; run on 1 May, it is 1 April 2026 |
| One-off rerun for another period | `--param period=2026-10-01..2026-10-31`, `--param region=South`; a number default stays a number |
| A typo in a parameter name or keyword | Stopped with a message (`Unknown parameter(s) regoin`, `period is a date range`), never bound as text |
| A query that fails | Names the SQL file and line: `bad.sql, line 2: no such column: custmer_name`; logged as ERROR |
| A query uses a parameter the pack does not define | Names the file, line and parameter before anything runs |
| A typo in the YAML (`totls:`) or a column the query does not return | Stopped with the sheet and the allowed keys or the columns available |
| Data checks | `min_rows`, `max_rows` (0 = "expect nothing"), `not_null`, and `reconcile` a column total with another query's total within a tolerance |
| Failed check | Red banner and table on the cover, listed on the console; `--strict` writes nothing and exits 2 |
| Formatting | Rs with Indian (12,34,567) or international grouping, %, dates, months; totals (`sum`, `average`, `ratio`); red / amber / green rules; frozen panes; column widths; native bar or line chart |
| Cover sheet | Status banner, run details, every parameter with its source, contents with links, check results; a "back to cover" link on every sheet |
| History | Each query's rows, seconds and status in the Run Log sheet and appended to `run_log.csv` |
| Burst file names | Filled from a pattern; values made file-safe (`West / Central` becomes `West-Central`); two values that would give the same file name are an error |
| A password in the connection string | Masked as `****` on the cover and the console |

## How to Use

```bash
pip install -r requirements.txt
```

Rebuild the sample database (optional; it is included):

```bash
python make_sample_data.py
```

Build the pack:

```bash
python report_factory.py
```

Report a different month, for one region:

```bash
python report_factory.py --as-of 2026-11-01 --param region=South --output output/South_October.xlsx
```

See what every date keyword means for a given day:

```bash
python report_factory.py --keywords --as-of 2026-04-01
```

Redraw the README pictures:

```bash
python make_readme_images.py
```

Run the tests:

```bash
python -m pytest
```

| Option | Default | Description |
|---|---|---|
| `pack` | `packs/month_end.yaml` | The report pack to run |
| `--as-of` | pack's `as_of`, else today | The run date; the reporting month is the month before it |
| `--param NAME=VALUE` | | Override a pack parameter; repeat for more |
| `--database` | pack's `database` | Connection string that replaces the pack's |
| `--output` | pack's `output` pattern | Workbook to write (single run only) |
| `--burst` | off | One workbook per value of the pack's burst parameter |
| `--burst-values` | pack's list or query | Comma-separated values, e.g. `North,South` |
| `--strict` | off | Stop without writing a workbook if any check fails (exit code 2) |
| `--keywords` | | Print the date keywords for the as-of date and exit |

### Writing your own pack

A sheet needs only a query; everything else is optional:

```yaml
pack: Weekly Debtors
database: sqlite:///../data/distributor.db
sql_folder: ../sql
output: ../output/{pack_slug}_{period_end:%Y-%m-%d}.xlsx
parameters:
  period: last_month          # gives :period_start and :period_end
  region: All
sheets:
  - query: aged_receivables.sql
    title: "Aged receivables at {period_end:%d-%b-%Y}"
    columns: {total_outstanding: currency, over_60_pct: percent}
    totals: [total_outstanding]
    conditional:
      - {column: over_60_pct, when: above, value: 0.15, colour: red}
    checks:
      min_rows: 1
      not_null: [region]
```

`packs/month_end.yaml` uses every option, with comments.

### Pointing it at SQL Server or PostgreSQL

The tool talks to the database through a small adapter chosen by the connection string. SQL files always use `:name` placeholders; the adapter rewrites them into the driver's own style (`?` for pyodbc, `%(name)s` for psycopg2) and the driver binds the values, so the safety above still holds. It skips string literals, comments and PostgreSQL `::` casts when doing this (a test covers it).

| Database | Connection string | Driver to install |
|---|---|---|
| SQLite | `sqlite:///data/sales.db` (relative to the pack file) | none, built in |
| PostgreSQL | `postgresql://user:password@server:5432/sales` | `pip install psycopg2` |
| SQL Server | `mssql://Driver={ODBC Driver 18 for SQL Server};Server=sql01;Database=Sales;Trusted_Connection=yes` | `pip install pyodbc` plus the Microsoft ODBC driver |

```bash
python report_factory.py --database "postgresql://report_user:secret@db01:5432/sales"
```

The sample SQL files are written in SQLite's dialect (`substr` for the month, `julianday` for ageing). On another database those few date functions need the local equivalent (`FORMAT(invoice_date, 'yyyy-MM')` on SQL Server, `to_char(invoice_date, 'YYYY-MM')` on PostgreSQL); the pack, the parameters and the checks stay as they are.

## About the Data and the Limits

- **The sample data is generated** by `make_sample_data.py` with a fixed seed. Company, customer and product names are made up, and emails use `example.com`. Seasonality, growth, late payers and three disputed invoices are built in; targets are set at roughly the run rate plus a stretch. Exactly one data issue is planted on purpose: credit note CN/26-27/0073 is ten times the value of the goods returned.
- The sample pack pins `as_of: 2026-12-01` because the data ends on 30 November 2026. Delete that line for real use and the as-of date becomes today.
- Only the SQLite adapter has been run. The SQL Server and PostgreSQL paths are written to their drivers' documented interfaces and the placeholder conversion is tested, but they have not been run against a live server.
- sqlite3 does not report line numbers, so the line in an error message is found by searching for the word the database complained about (for example the misspelt column). It is right for the common errors (unknown column or table, syntax error near a word) and is left out rather than guessed when the message names nothing.
- Totals and checks run on what the queries return. Each query runs once per sheet, so a very large result belongs in a summarising query, not in the pack.
- The tool writes the workbook; emailing it is left to the existing process (or to a sister project, [python-excel-report-distributor](https://github.com/Swami529796/python-excel-report-distributor)).

## Project Structure

```
sql-report-factory/
├── report_factory.py           # the tool: parameters, database adapter, checks, workbook
├── make_sample_data.py         # builds data/distributor.db (fixed seed, one planted issue)
├── make_readme_images.py       # draws the README pictures from the same query results
├── packs/
│   └── month_end.yaml          # the sample report pack, every option used and commented
├── sql/                        # 8 parameterised queries
│   ├── region_vs_target.sql
│   ├── monthly_sales_summary.sql
│   ├── top_customers.sql
│   ├── product_mix.sql
│   ├── returns_rate.sql
│   ├── credit_note_exceptions.sql
│   ├── aged_receivables.sql
│   └── year_on_year.sql
├── data/
│   └── distributor.db          # sample SQLite database (816 KB)
├── tests/
│   └── test_report_factory.py  # 8 tests
├── images/                     # pictures for this README
├── output/                     # generated workbooks and run_log.csv (not in git)
├── requirements.txt
├── README.md
└── LICENSE
```

## Roadmap

- [ ] A `--compare` option that puts last month's pack beside this month's and highlights changes
- [ ] Checks that compare a figure with the same figure last month (for example "sales moved more than 30%")
- [ ] Optional CSV and PDF output alongside the workbook

---

**Author:** [Swaminathan Narayanan](https://www.linkedin.com/in/swaminathan-narayanan-9781a7154/): Data Analytics | Excel & VBA Automation | Python | SQL | Power BI
