"""SQL Report Factory: a folder of SQL files + a YAML report pack -> one finished Excel pack.

Month-end reporting often means opening a dozen saved queries, changing the dates in each
one, running them by hand, pasting the results into a workbook and formatting it. A date
that is not changed silently reports last month's numbers. This script does the whole job
from one command:

    1. Read the pack (YAML): which SQL files to run, sheet names, formats, totals,
       colour rules, charts and data checks.
    2. Work out the parameters: pack defaults, then --param overrides, then date keywords
       such as last_month or fy_to_date resolved from the as-of date.
    3. Run every query with its parameters BOUND by the database driver. Values are never
       pasted into the SQL text, so a value such as  '; DROP TABLE x; --  is only ever
       data, and a name such as D'Souza needs no quoting.
    4. Run the data checks (enough rows, no blanks, totals that must reconcile across
       queries). A failed check is shown on the cover sheet and the console; --strict stops.
    5. Write the workbook: a cover sheet (status, parameters, contents with links, checks),
       one formatted sheet per query and a run log. Every run is also appended to
       run_log.csv next to the workbook.

Burst mode (--burst) runs the same pack once per value of one parameter, for example one
workbook per region, and names each file from a pattern.

Usage:
    python report_factory.py
    python report_factory.py packs/month_end.yaml --as-of 2026-12-01
    python report_factory.py --param region=South --param top_n=10
    python report_factory.py --burst
    python report_factory.py --strict
    python report_factory.py --keywords --as-of 2026-04-01

Exit codes: 0 = workbook written (check the cover for failed checks), 1 = pack or query
error, 2 = --strict and a check failed (no workbook written).

Author : Swaminathan Narayanan
Repo   : https://github.com/Swami529796/sql-report-factory
"""
from __future__ import annotations

import argparse
import csv
import importlib
import re
import sqlite3
import sys
import time
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

import yaml
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

HERE = Path(__file__).parent
DEFAULT_PACK = HERE / "packs" / "month_end.yaml"

NAVY, LIGHT_BLUE, AMBER, GREY = "1F4E78", "9DB7D5", "E08A00", "595959"
SERIES_COLOURS = [NAVY, LIGHT_BLUE, AMBER, GREY]
RULE_COLOURS = {"red": ("FFC7CE", "9C0006"), "amber": ("FFEB9C", "9C5700"), "green": ("C6EFCE", "006100")}

# Excel number formats. "Rs" is written as text in the format, so the cell stays a number.
INDIAN_RUPEES = r'[>=10000000]"Rs "##\,##\,##\,##0;[>=100000]"Rs "##\,##\,##0;"Rs "#,##0'
NUMBER_FORMATS = {
    "currency": '"Rs "#,##0;[Red]-"Rs "#,##0',      # replaced by INDIAN_RUPEES when number_style: indian
    "percent": "0.0%",
    "integer": "#,##0",
    "decimal": "#,##0.00",
    "date": "dd-mmm-yyyy",
    "month": "mmm-yyyy",
    "text": "@",
}
TOTAL_FUNCTIONS = {"sum": "SUM", "average": "AVERAGE", "count": "COUNT", "min": "MIN", "max": "MAX"}
HEADER_ROW, FIRST_ROW = 4, 5

PACK_KEYS = {"pack", "description", "database", "sql_folder", "output", "number_style", "as_of",
             "parameters", "burst", "sheets"}
SHEET_KEYS = {"id", "query", "sheet", "title", "headers", "columns", "totals", "conditional", "freeze",
              "widths", "chart", "checks"}
CHECK_KEYS = {"min_rows", "max_rows", "not_null", "reconcile"}
RESERVED_SHEETS = {"cover", "run log"}


class PackError(Exception):
    """Something is wrong with the pack, the parameters or the database settings."""


class QueryError(Exception):
    """A query failed. Names the SQL file and, where it can be found, the line."""

    def __init__(self, sql_file: Path, line: int | None, message: str):
        self.sql_file, self.line, self.message = sql_file, line, message
        where = f"{sql_file.name}, line {line}" if line else sql_file.name
        super().__init__(f"{where}: {message}")


class StrictStop(Exception):
    """--strict was given and at least one data check failed."""


# --------------------------------------------------------------------------------------
# Date keywords
# --------------------------------------------------------------------------------------

def _first_of_month(day: date) -> date:
    return day.replace(day=1)


def _add_months(first: date, months: int) -> date:
    years, month = divmod(first.month - 1 + months, 12)
    return date(first.year + years, month + 1, 1)


def _month_end(day: date) -> date:
    return _add_months(_first_of_month(day), 1) - timedelta(days=1)


def _fy_start(day: date) -> date:
    """1 April of the Indian financial year (April to March) that contains the day."""
    return date(day.year if day.month >= 4 else day.year - 1, 4, 1)


def date_ranges(as_of: date) -> dict[str, tuple[date, date]]:
    """Every range keyword, worked out from the as-of date.

    The as-of date is the day the pack is run. The reporting month is the month before it,
    so running on 1 or 14 December reports November. Everything except month_to_date
    describes the reporting month, including the financial year: run on 1 April, fy_start
    is still 1 April of the year that has just ended, because the pack reports March.
    """
    report_start = _add_months(_first_of_month(as_of), -1)
    report_end = _month_end(report_start)
    fy = _fy_start(report_start)
    last_year = _add_months(report_start, -12)
    return {
        "last_month": (report_start, report_end),
        "month_to_date": (_first_of_month(as_of), as_of),
        "same_month_last_year": (last_year, _month_end(last_year)),
        "fy_to_date": (fy, report_end),
        "last_fy_to_date": (_add_months(fy, -12), _month_end(last_year)),
        "fy": (fy, _add_months(fy, 12) - timedelta(days=1)),
        "last_fy": (_add_months(fy, -12), fy - timedelta(days=1)),
        "last_12_months": (_add_months(report_start, -11), report_end),
    }


def date_keywords(as_of: date) -> dict[str, date]:
    """Single-date keywords: as_of plus <range>_start and <range>_end for every range."""
    singles = {"as_of": as_of}
    for name, (start, end) in date_ranges(as_of).items():
        singles[f"{name}_start"], singles[f"{name}_end"] = start, end
    return singles


ISO_DATE = re.compile(r"\d{4}-\d{2}-\d{2}")


def _coerce(name: str, raw: Any, default: Any) -> Any:
    """Turn a command-line string into the same kind of value as the pack default."""
    if not isinstance(raw, str):
        return raw                                   # YAML already typed it (number, date)
    text = raw.strip()
    if isinstance(default, bool):
        return text.lower() in ("1", "true", "yes")
    if isinstance(default, int):
        try:
            return int(text)
        except ValueError:
            raise PackError(f"Parameter {name}: '{text}' is not a whole number") from None
    if isinstance(default, float):
        try:
            return float(text)
        except ValueError:
            raise PackError(f"Parameter {name}: '{text}' is not a number") from None
    if ISO_DATE.fullmatch(text):
        return date.fromisoformat(text)
    if isinstance(default, date) or name.endswith(("_start", "_end", "_date")):
        raise PackError(f"Parameter {name}: '{text}' is not a date (YYYY-MM-DD) or a known date keyword. "
                        "Run with --keywords to list them.")
    return text


def resolve_parameters(defaults: dict, overrides: dict[str, str], as_of: date
                       ) -> tuple[dict[str, Any], list[tuple[str, Any, str]]]:
    """Pack defaults -> command-line overrides -> date keywords.

    Returns the values to bind (name -> value) and, for the cover sheet, a list of
    (name, value, where it came from). A range keyword such as last_month on parameter
    `period` gives two values, period_start and period_end. On the command line a range
    can also be given as 2026-10-01..2026-10-31.
    """
    unknown = sorted(set(overrides) - set(defaults))
    if unknown:
        raise PackError(f"Unknown parameter(s) {', '.join(unknown)}. The pack defines: {', '.join(defaults)}")
    ranges, singles = date_ranges(as_of), date_keywords(as_of)
    values: dict[str, Any] = {"as_of": as_of}
    used: list[tuple[str, Any, str]] = [("as_of", as_of, "as-of date")]
    for name, default in defaults.items():
        raw = overrides.get(name, default)
        source = "command line" if name in overrides else "pack"
        text = raw.strip() if isinstance(raw, str) else None
        default_is_range = isinstance(default, str) and default.strip() in ranges
        if text in ranges or (text and ".." in text):
            if text in ranges:
                start, end, how = *ranges[text], f"{source}: {text}"
            else:
                first, _, last = text.partition("..")
                start, end, how = _coerce(f"{name}_start", first, None), _coerce(f"{name}_end", last, None), source
                if start > end:
                    raise PackError(f"Parameter {name}: the range {text} ends before it starts")
            for suffix, value in (("start", start), ("end", end)):
                values[f"{name}_{suffix}"] = value
                used.append((f"{name}_{suffix}", value, how))
            continue
        if default_is_range:
            raise PackError(f"Parameter {name} is a date range: give a range keyword such as last_month, "
                            f"or two dates as 2026-10-01..2026-10-31 (got '{raw}')")
        if text in singles:
            value, how = singles[text], f"{source}: {text}"
        else:
            value, how = _coerce(name, raw, default), source
        values[name] = value
        used.append((name, value, how))
    return values, used


# --------------------------------------------------------------------------------------
# Database adapter
# --------------------------------------------------------------------------------------

# One pass over the SQL text that skips string literals, quoted names and comments, so a
# ':name' inside 'text' or -- a comment is never mistaken for a parameter. '::' is a
# PostgreSQL cast (value::date), not a parameter.
_SQL_TOKENS = re.compile(
    r"'(?:[^']|'')*'"            # string literal
    r'|"(?:[^"]|"")*"'           # quoted identifier
    r"|--[^\n]*"                 # line comment
    r"|/\*.*?\*/"                # block comment
    r"|::"                       # cast
    r"|(?<![\w:]):([A-Za-z_]\w*)",  # :name parameter
    re.DOTALL)


def scan_parameters(sql: str) -> list[tuple[str, int]]:
    """Every :name parameter in the SQL with the line it is on, in order."""
    return [(m.group(1), sql.count("\n", 0, m.start()) + 1)
            for m in _SQL_TOKENS.finditer(sql) if m.group(1)]


def convert_placeholders(sql: str, style: str) -> tuple[str, list[str]]:
    """Rewrite :name placeholders into the driver's own style.

    named    (sqlite3)  :name       unchanged
    qmark    (pyodbc)   ?           values passed as a list in the order they appear
    pyformat (psycopg2) %(name)s    a literal % elsewhere in the SQL is doubled to %%
    """
    names, pieces, position = [], [], 0
    for match in _SQL_TOKENS.finditer(sql):
        name = match.group(1)
        if not name:
            continue
        names.append(name)
        pieces.append(sql[position:match.start()])
        pieces.append({"named": f":{name}", "qmark": "?", "pyformat": f"%({name})s"}[style])
        position = match.end()
    pieces.append(sql[position:])
    if style == "pyformat":
        pieces = [p if i % 2 else p.replace("%", "%%") for i, p in enumerate(pieces)]
    return ("".join(pieces) if style != "named" else sql), names


def _driver(module: str, label: str):
    try:
        return importlib.import_module(module)
    except ImportError:
        raise PackError(f"{label} needs the {module} driver, which is not installed: pip install {module}") from None


def mask_password(url: str) -> str:
    """Hide a password in a connection string before it is printed or written to the cover."""
    url = re.sub(r"(//[^:/@]+:)[^@]+@", r"\1****@", url)
    return re.sub(r"(?i)(pwd|password)=[^;]*", r"\1=****", url)


class Database:
    """A small adapter: one connection string, one way to run a parameterised query.

        sqlite:///data/sales.db                          built in; opened read-only
        postgresql://user:password@server:5432/sales     needs psycopg2
        mssql://Driver={ODBC Driver 18 for SQL Server};Server=sql01;Database=Sales;Trusted_Connection=yes
                                                         needs pyodbc; the part after mssql:// is an ODBC string

    SQL files always use :name placeholders; the adapter converts them to the driver's style
    and the driver binds the values.
    """

    def __init__(self, url: str, base_dir: Path | None = None):
        self.url = url
        scheme, separator, rest = url.partition("://")
        if not separator:
            raise PackError(f"Database '{url}' is not a connection string such as sqlite:///data/sales.db")
        scheme = scheme.lower()
        if scheme == "sqlite":
            path = Path(rest[1:] if rest.startswith("/") else rest)
            if not path.is_absolute():
                path = (base_dir or Path.cwd()) / path
            if not path.exists():
                raise PackError(f"SQLite database not found: {path.resolve()}")
            # read-only: a reporting run can never change the data, whatever a query says
            self.connection = sqlite3.connect(path.resolve().as_uri() + "?mode=ro", uri=True)
            self.style = "named"
        elif scheme in ("postgresql", "postgres"):
            self.connection = _driver("psycopg2", "PostgreSQL").connect(url)
            self.style = "pyformat"
        elif scheme in ("mssql", "sqlserver"):
            self.connection = _driver("pyodbc", "SQL Server").connect(rest)
            self.style = "qmark"
        else:
            raise PackError(f"Unsupported database type '{scheme}'. Use sqlite, postgresql or mssql.")

    def run(self, sql: str, params: dict[str, Any]) -> tuple[list[str], list[tuple]]:
        text, names = convert_placeholders(sql, self.style)
        values = {name: self._value(params[name]) for name in names}
        arguments = [values[name] for name in names] if self.style == "qmark" else values
        cursor = self.connection.cursor()
        try:
            cursor.execute(text, arguments)
            if cursor.description is None:
                raise PackError("the statement returned no result set (a report query must be a SELECT)")
            return [d[0] for d in cursor.description], [tuple(row) for row in cursor.fetchall()]
        finally:
            cursor.close()

    def _value(self, value: Any) -> Any:
        # sqlite3 stores dates as ISO text; other drivers take real date objects
        return value.isoformat() if self.style == "named" and isinstance(value, date) else value

    def close(self) -> None:
        self.connection.close()


_ERROR_TOKENS = [r"no such (?:column|table|function): ([\w.]+)", r'near "([^"]+)"',
                 r"ambiguous column name: ([\w.]+)", r'column "([\w.]+)" does not exist',
                 r"Invalid column name '([\w.]+)'", r"Invalid object name '([\w.]+)'"]


def locate_error_line(sql: str, message: str) -> int | None:
    """Find the line the database complained about by searching for the word it named.

    sqlite3 does not report line numbers, but its messages name the culprit
    ('no such column: c.custmer_name', 'near "FORM": syntax error'). The first line
    (outside comments) that contains that word is reported. Returns None if not found.
    """
    for pattern in _ERROR_TOKENS:
        match = re.search(pattern, message)
        if not match:
            continue
        word = re.compile(rf"(?<![\w.]){re.escape(match.group(1))}(?!\w)", re.IGNORECASE)
        for number, line in enumerate(sql.splitlines(), start=1):
            if word.search(line.split("--")[0]):
                return number
    return None


def run_query(db: Database, sql_file: Path, params: dict[str, Any]) -> tuple[list[str], list[tuple]]:
    sql = sql_file.read_text(encoding="utf-8")
    for name, line in scan_parameters(sql):
        if name not in params:
            raise QueryError(sql_file, line, f"parameter :{name} is not defined in the pack "
                             f"(available: {', '.join(sorted(params))})")
    try:
        return db.run(sql, params)
    except PackError as exc:
        raise QueryError(sql_file, None, str(exc)) from exc
    except Exception as exc:  # every driver has its own error classes; all carry a message
        raise QueryError(sql_file, locate_error_line(sql, str(exc)), str(exc).strip()) from exc


# --------------------------------------------------------------------------------------
# The pack
# --------------------------------------------------------------------------------------

def prettify(name: str) -> str:
    """net_sales -> Net Sales, achievement_pct -> Achievement %"""
    words = name.replace("_pct", " %").replace("_", " ").split()
    return " ".join(w if w == "%" else w[:1].upper() + w[1:] for w in words)


def slug(text: str) -> str:
    return re.sub(r"[^A-Za-z0-9]+", "-", str(text)).strip("-") or "blank"


def fill(pattern: str, values: dict[str, Any], where: str) -> str:
    """Fill {name} and {name:%b %Y} placeholders from the parameters."""
    try:
        return str(pattern).format(**values)
    except KeyError as exc:
        raise PackError(f"{where}: '{pattern}' uses {{{exc.args[0]}}}, which is not a parameter") from None
    except (ValueError, IndexError) as exc:
        raise PackError(f"{where}: cannot fill '{pattern}': {exc}") from None


def _unknown_keys(mapping: dict, allowed: set[str], where: str) -> None:
    extra = sorted(set(mapping) - allowed)
    if extra:
        raise PackError(f"{where}: unknown key(s) {', '.join(extra)}. Allowed: {', '.join(sorted(allowed))}")


def load_pack(path: Path) -> dict:
    """Read and check the pack YAML. Problems are reported with where they are, never skipped."""
    path = Path(path)
    if not path.exists():
        raise PackError(f"Pack file not found: {path}")
    try:
        pack = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    except yaml.YAMLError as exc:
        raise PackError(f"{path.name} is not valid YAML: {exc}") from None
    if not isinstance(pack, dict):
        raise PackError(f"{path.name}: expected keys such as pack, database and sheets")
    _unknown_keys(pack, PACK_KEYS, path.name)
    for required in ("pack", "database", "sheets"):
        if not pack.get(required):
            raise PackError(f"{path.name}: '{required}' is required")
    pack["_path"], pack["_base"] = path, path.parent
    pack["_sql_folder"] = path.parent / pack.get("sql_folder", "sql")
    pack["parameters"] = pack.get("parameters") or {}
    if pack.setdefault("number_style", "indian") not in ("indian", "international"):
        raise PackError(f"{path.name}: number_style must be indian or international")

    ids, names = set(), set()
    for number, sheet in enumerate(pack["sheets"], start=1):
        where = f"{path.name}, sheets[{number}]"
        if not isinstance(sheet, dict) or "query" not in sheet:
            raise PackError(f"{where}: every sheet needs a 'query' (an .sql file name)")
        _unknown_keys(sheet, SHEET_KEYS, where)
        sql_file = pack["_sql_folder"] / sheet["query"]
        if not sql_file.exists():
            raise PackError(f"{where}: SQL file not found: {sql_file}")
        sheet["_sql_file"] = sql_file
        sheet.setdefault("id", Path(sheet["query"]).stem)
        sheet.setdefault("sheet", prettify(sheet["id"])[:31])
        if sheet["id"] in ids:
            raise PackError(f"{where}: id '{sheet['id']}' is used twice")
        name = sheet["sheet"]
        if len(name) > 31 or re.search(r"[\[\]:*?/\\]", name) or name.lower() in RESERVED_SHEETS or name.lower() in names:
            raise PackError(f"{where}: '{name}' cannot be used as a sheet name (31 characters at most, "
                            "none of [ ] : * ? / \\, unique, not Cover or Run Log)")
        ids.add(sheet["id"])
        names.add(name.lower())
        for column, kind in (sheet.get("columns") or {}).items():
            if kind not in NUMBER_FORMATS:
                raise PackError(f"{where}: column {column} has format '{kind}'. Use one of {', '.join(NUMBER_FORMATS)}")
        checks = sheet.get("checks") or {}
        _unknown_keys(checks, CHECK_KEYS, f"{where} checks")
        for rule in checks.get("reconcile") or []:
            other = str(rule.get("with", ""))
            if "." not in other or "column" not in rule:
                raise PackError(f"{where}: a reconcile check needs 'column' and 'with: <sheet id>.<column>'")
    for sheet in pack["sheets"]:
        for rule in (sheet.get("checks") or {}).get("reconcile") or []:
            if rule["with"].split(".")[0] not in ids:
                raise PackError(f"sheet {sheet['id']}: reconcile refers to '{rule['with']}', "
                                f"but there is no sheet with id {rule['with'].split('.')[0]}")

    burst = pack.get("burst")
    if burst:
        parameter = burst.get("parameter")
        if parameter not in pack["parameters"]:
            raise PackError(f"{path.name}: burst parameter '{parameter}' is not in parameters")
        if "{" + parameter not in str(burst.get("output", "")):
            raise PackError(f"{path.name}: burst output must contain {{{parameter}}}, or every file "
                            "would overwrite the last")
    return pack


def output_path(pattern: str, values: dict[str, Any], base: Path, where: str = "output") -> Path:
    """Fill a file name pattern. Text values are made safe for file names (West / Central -> West-Central)."""
    safe = {k: slug(v) if isinstance(v, str) else v for k, v in values.items()}
    path = Path(fill(pattern, safe, where))
    return path if path.is_absolute() else (base / path).resolve()


def burst_file_names(pattern: str, parameter: str, burst_values: list, values: dict[str, Any],
                     base: Path) -> list[Path]:
    """One file name per burst value. Two values that would give the same file name are an error."""
    paths = [output_path(pattern, {**values, parameter: value}, base, "burst output") for value in burst_values]
    seen: dict[Path, Any] = {}
    for value, path in zip(burst_values, paths):
        if path in seen:
            raise PackError(f"Burst values '{seen[path]}' and '{value}' both give the file name {path.name}")
        seen[path] = value
    return paths


# --------------------------------------------------------------------------------------
# Running the pack and the checks
# --------------------------------------------------------------------------------------

@dataclass
class QueryResult:
    spec: dict
    columns: list[str]
    rows: list[tuple]
    seconds: float

    def values(self, column: str) -> list:
        return [row[self.columns.index(column)] for row in self.rows]


@dataclass
class CheckResult:
    sheet: str
    check: str
    passed: bool
    detail: str


@dataclass
class BuildResult:
    pack: dict
    as_of: date
    values: dict[str, Any]
    used: list[tuple[str, Any, str]]
    results: list[QueryResult] = field(default_factory=list)
    checks: list[CheckResult] = field(default_factory=list)
    log: list[dict] = field(default_factory=list)
    workbook: Path | None = None
    run_at: datetime = field(default_factory=datetime.now)
    burst_label: str = ""
    database: str = ""

    @property
    def failed(self) -> list[CheckResult]:
        return [c for c in self.checks if not c.passed]


def rupees(value: float) -> str:
    """Rs with Indian digit grouping: 1234567.5 -> Rs 12,34,567.50"""
    sign, whole, fraction = ("-" if value < 0 else ""), *f"{abs(value):.2f}".split(".")
    if len(whole) > 3:
        head, groups = whole[:-3], []
        while len(head) > 2:
            groups.insert(0, head[-2:])
            head = head[:-2]
        whole = ",".join(([head] if head else []) + groups + [whole[-3:]])
    return f"{sign}Rs {whole}.{fraction}"


def _total(result: QueryResult, column: str) -> float:
    return sum(v for v in result.values(column) if isinstance(v, (int, float)))


def _require_columns(spec: dict, result: QueryResult) -> None:
    """Every column the pack mentions must exist in the query result."""
    mentioned = set(spec.get("columns") or {}) | set(spec.get("headers") or {}) | set(spec.get("widths") or {})
    totals = spec.get("totals") or {}
    mentioned |= set(totals)
    for how in (totals.values() if isinstance(totals, dict) else []):
        if isinstance(how, dict):
            mentioned |= set(how.get("ratio", []))
    mentioned |= {rule.get("column") for rule in spec.get("conditional") or []}
    mentioned |= {rule["other"] for rule in spec.get("conditional") or [] if "other" in rule}
    chart = spec.get("chart") or {}
    mentioned |= ({chart["x"]} | set(chart.get("y", []))) if chart else set()
    checks = spec.get("checks") or {}
    mentioned |= set(checks.get("not_null") or []) | {r["column"] for r in checks.get("reconcile") or []}
    missing = sorted(m for m in mentioned if m not in result.columns)
    if missing:
        raise PackError(f"sheet {spec['id']}: the pack refers to column(s) {', '.join(missing)}, "
                        f"which {spec['query']} does not return (it returns: {', '.join(result.columns)})")


def _rows(count: int) -> str:
    return f"{count} row{'s' * (count != 1)} returned"


def run_checks(results: list[QueryResult]) -> list[CheckResult]:
    by_id = {r.spec["id"]: r for r in results}
    outcome = []
    for result in results:
        name, checks = result.spec["sheet"], result.spec.get("checks") or {}
        count = len(result.rows)
        if "min_rows" in checks:
            n = checks["min_rows"]
            outcome.append(CheckResult(name, f"at least {n} row{'s' * (n != 1)}", count >= n, _rows(count)))
        if "max_rows" in checks:
            n = checks["max_rows"]
            label = "no rows expected" if n == 0 else f"at most {n} row{'s' * (n != 1)}"
            outcome.append(CheckResult(name, label, count <= n, _rows(count)))
        for column in checks.get("not_null") or []:
            blanks = sum(1 for v in result.values(column) if v is None or (isinstance(v, str) and not v.strip()))
            outcome.append(CheckResult(name, f"no blanks in {column}", blanks == 0,
                                       f"{blanks} blank value(s)" if blanks else "none blank"))
        for rule in checks.get("reconcile") or []:
            other_id, other_column = rule["with"].split(".", 1)
            other = by_id[other_id]
            if other_column not in other.columns:
                raise PackError(f"sheet {result.spec['id']}: reconcile refers to {rule['with']}, "
                                f"but {other.spec['query']} has no column {other_column}")
            tolerance = float(rule.get("tolerance", 1.0))
            mine, theirs = _total(result, rule["column"]), _total(other, other_column)
            difference = mine - theirs
            passed = abs(difference) <= tolerance
            detail = (f"{rule['column']} {rupees(mine)} vs {other.spec['sheet']} {other_column} {rupees(theirs)}: "
                      f"difference {rupees(difference)}" + ("" if passed else f", over the {rupees(tolerance)} tolerance"))
            outcome.append(CheckResult(name, f"{rule['column']} reconciles with {rule['with']}", passed, detail))
    return outcome


def build_pack(pack: dict, as_of: date, overrides: dict[str, str] | None = None, *,
               database: str | None = None, output: Path | None = None, strict: bool = False,
               burst: tuple[str, Any] | None = None, burst_label: str = "") -> BuildResult:
    """Run every query in the pack, check the results and write the workbook."""
    overrides = dict(overrides or {})
    if burst:
        overrides[burst[0]] = burst[1]
    values, used = resolve_parameters(pack["parameters"], overrides, as_of)
    values["pack_slug"] = slug(pack["pack"]).lower()
    url = database or pack["database"]
    build = BuildResult(pack, as_of, values, used, burst_label=burst_label, database=mask_password(url))
    db = Database(url, Path.cwd() if database else pack["_base"])
    try:
        for spec in pack["sheets"]:
            started = time.perf_counter()
            try:
                columns, rows = run_query(db, spec["_sql_file"], values)
            except QueryError as exc:
                build.log.append({"query": spec["query"], "sheet": spec["sheet"], "rows": "", "status": "ERROR",
                                  "seconds": round(time.perf_counter() - started, 3), "message": str(exc)})
                exc.build = build
                raise
            seconds = time.perf_counter() - started
            result = QueryResult(spec, columns, rows, seconds)
            _require_columns(spec, result)
            build.results.append(result)
            build.log.append({"query": spec["query"], "sheet": spec["sheet"], "rows": len(rows),
                              "seconds": round(seconds, 3), "status": "OK", "message": ""})
    finally:
        db.close()

    build.checks = run_checks(build.results)
    if strict and build.failed:
        error = StrictStop(f"{len(build.failed)} data check(s) failed; --strict, so no workbook was written")
        error.build = build
        raise error
    build.workbook = output or output_path(pack.get("output", "output/{pack_slug}.xlsx"), values, pack["_base"])
    write_workbook(build)
    return build


def burst_values(pack: dict, as_of: date, database: str | None) -> list:
    burst = pack["burst"]
    if burst.get("values"):
        return list(burst["values"])
    if not burst.get("values_query"):
        raise PackError("burst needs 'values' (a list) or 'values_query' (SQL returning one column)")
    values, _ = resolve_parameters(pack["parameters"], {}, as_of)
    db = Database(database or pack["database"], Path.cwd() if database else pack["_base"])
    try:
        _, rows = db.run(burst["values_query"], values)
    except Exception as exc:
        raise PackError(f"burst values_query failed: {exc}") from None
    finally:
        db.close()
    return [row[0] for row in rows if row[0] is not None]


# --------------------------------------------------------------------------------------
# The workbook
# --------------------------------------------------------------------------------------

TITLE_FONT = Font(bold=True, size=14, color=NAVY)
NOTE_FONT = Font(italic=True, color=GREY)
HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", start_color=NAVY, end_color=NAVY)
SECTION_FONT = Font(bold=True, size=12, color=NAVY)
LINK_FONT = Font(color="0563C1", underline="single")
BOLD = Font(bold=True)
TOP_LINE = Border(top=Side(style="thin", color=GREY), bottom=Side(style="double", color=GREY))


def _number_format(kind: str, indian: bool) -> str:
    return INDIAN_RUPEES if kind == "currency" and indian else NUMBER_FORMATS[kind]


def _cell_value(value: Any, kind: str) -> Any:
    """Dates come back from SQLite as text; turn them into real Excel dates."""
    if isinstance(value, str):
        try:
            if kind == "date":
                return date.fromisoformat(value[:10])
            if kind == "month" and re.fullmatch(r"\d{4}-\d{2}", value):
                return date(int(value[:4]), int(value[5:7]), 1)
        except ValueError:
            pass                                         # left as text, so it is visible
    return value


def _guess_format(result: QueryResult, index: int) -> str:
    sample = next((row[index] for row in result.rows if row[index] is not None), None)
    if isinstance(sample, bool) or sample is None or isinstance(sample, str):
        return "text"
    return "integer" if isinstance(sample, int) else "decimal"


def _link(cell, sheet: str, text: str) -> None:
    """A link to another sheet in the same workbook."""
    cell.value = text
    cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{sheet}'!A1", display=text)
    cell.font = LINK_FONT


def _parameter_text(value: Any) -> str:
    return value.strftime("%d-%b-%Y") if isinstance(value, date) else str(value)


def write_data_sheet(ws, result: QueryResult, build: BuildResult) -> None:
    spec, values = result.spec, build.values
    indian = build.pack["number_style"] == "indian"
    where = f"sheet {spec['id']}"
    ws["A1"] = fill(spec.get("title", spec["sheet"]), values, where)
    ws["A1"].font = TITLE_FONT
    used = dict.fromkeys(name for name, _ in scan_parameters(spec["_sql_file"].read_text(encoding="utf-8")))
    ws["A2"] = (f"Source: {spec['query']}  |  Parameters: "
                + ", ".join(f"{name} = {_parameter_text(values[name])}" for name in used))
    ws["A2"].font = NOTE_FONT
    _link(ws["A3"], "Cover", "<< Back to cover")

    headers, formats = spec.get("headers") or {}, spec.get("columns") or {}
    kinds = [formats.get(c) or _guess_format(result, i) for i, c in enumerate(result.columns)]
    for col, name in enumerate(result.columns, start=1):
        cell = ws.cell(HEADER_ROW, col, fill(headers.get(name, prettify(name)), values, where))
        cell.font, cell.fill = HEADER_FONT, HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[HEADER_ROW].height = 30
    for r, row in enumerate(result.rows, start=FIRST_ROW):
        for col, (value, kind) in enumerate(zip(row, kinds), start=1):
            cell = ws.cell(r, col, _cell_value(value, kind))
            cell.number_format = _number_format(kind, indian)
    last = FIRST_ROW + len(result.rows) - 1
    letter = {name: get_column_letter(i) for i, name in enumerate(result.columns, start=1)}

    if not result.rows:
        ws.cell(FIRST_ROW, 1, "No rows returned for these parameters.").font = NOTE_FONT
    else:
        _write_totals(ws, spec, result, kinds, letter, last, indian)
        _write_conditional(ws, spec, letter, last)
        ws.auto_filter.ref = f"A{HEADER_ROW}:{get_column_letter(len(result.columns))}{last}"
        if spec.get("chart"):
            _write_chart(ws, spec, result, letter, last, values)
    ws.freeze_panes = spec.get("freeze", f"A{FIRST_ROW}")

    widths = spec.get("widths") or {}
    for i, name in enumerate(result.columns):
        longest = max([len(str(ws.cell(HEADER_ROW, i + 1).value)) * 0.8]
                      + [len(f"{row[i]:,.0f}") + 4 if isinstance(row[i], (int, float)) else len(str(row[i] or ""))
                         for row in result.rows[:200]])
        ws.column_dimensions[letter[name]].width = widths.get(name, min(max(longest + 2, 10), 45))
    ws.column_dimensions["A"].width = max(ws.column_dimensions["A"].width, 14)


def _write_totals(ws, spec, result, kinds, letter, last, indian) -> None:
    totals = spec.get("totals") or {}
    if isinstance(totals, list):
        totals = {column: "sum" for column in totals}
    if not totals:
        return
    row = last + 1
    for col in range(1, len(result.columns) + 1):
        ws.cell(row, col).border = TOP_LINE
        ws.cell(row, col).font = BOLD
    if result.columns[0] not in totals:
        ws.cell(row, 1, "Total")
    for column, how in totals.items():
        target = letter[column]
        if isinstance(how, dict) and "ratio" in how:
            top, bottom = (letter[c] for c in how["ratio"])
            formula = f'=IFERROR({top}{row}/{bottom}{row},"")'
        elif how in TOTAL_FUNCTIONS:
            formula = f"={TOTAL_FUNCTIONS[how]}({target}{FIRST_ROW}:{target}{last})"
        else:
            raise PackError(f"sheet {spec['id']}: total '{how}' for {column} is not one of "
                            f"{', '.join(TOTAL_FUNCTIONS)} or {{ratio: [a, b]}}")
        cell = ws.cell(row, result.columns.index(column) + 1, formula)
        cell.number_format = _number_format(kinds[result.columns.index(column)], indian)


def _write_conditional(ws, spec, letter, last) -> None:
    for rule in spec.get("conditional") or []:
        when = rule.get("when")
        colour = rule.get("colour", "red" if when == "negative" else "amber")
        if colour not in RULE_COLOURS:
            raise PackError(f"sheet {spec['id']}: colour '{colour}' is not one of {', '.join(RULE_COLOURS)}")
        background, text = RULE_COLOURS[colour]
        style = {"fill": PatternFill("solid", start_color=background, end_color=background),
                 "font": Font(color=text), "stopIfTrue": True}
        column = letter[rule["column"]]
        cells = f"{column}{FIRST_ROW}:{column}{last}"
        if when == "negative":
            excel_rule = CellIsRule(operator="lessThan", formula=["0"], **style)
        elif when in ("below", "above"):
            if "value" not in rule:
                raise PackError(f"sheet {spec['id']}: rule '{when}' on {rule['column']} needs a value")
            excel_rule = CellIsRule(operator="lessThan" if when == "below" else "greaterThan",
                                    formula=[str(rule["value"])], **style)
        elif when == "below_column":
            other = letter[rule["other"]]
            excel_rule = FormulaRule(formula=[f"{column}{FIRST_ROW}<{other}{FIRST_ROW}"], **style)
        else:
            raise PackError(f"sheet {spec['id']}: conditional 'when' must be negative, below, above or "
                            f"below_column (got '{when}')")
        ws.conditional_formatting.add(cells, excel_rule)


def _write_chart(ws, spec, result, letter, last, values) -> None:
    settings = spec["chart"]
    kind = settings.get("type", "bar")
    if kind not in ("bar", "line"):
        raise PackError(f"sheet {spec['id']}: chart type must be bar or line")
    chart = BarChart() if kind == "bar" else LineChart()
    if kind == "bar":
        chart.type, chart.grouping, chart.gapWidth = "col", "clustered", 60
    chart.title = fill(settings.get("title", spec["sheet"]), values, f"sheet {spec['id']} chart")
    chart.height, chart.width = 7.5, 17
    chart.legend.position = "b"
    chart.y_axis.numFmt = "#,##0"
    chart.x_axis.delete = chart.y_axis.delete = False
    for column in settings["y"]:
        index = result.columns.index(column) + 1
        chart.add_data(Reference(ws, min_col=index, min_row=HEADER_ROW, max_row=last), titles_from_data=True)
    x_index = result.columns.index(settings["x"]) + 1
    chart.set_categories(Reference(ws, min_col=x_index, min_row=FIRST_ROW, max_row=last))
    if (spec.get("columns") or {}).get(settings["x"]) == "month":
        chart.x_axis.number_format = "mmm-yy"
    for series, colour in zip(chart.series, SERIES_COLOURS):
        if kind == "bar":
            series.graphicalProperties.solidFill = colour
            series.graphicalProperties.line.solidFill = colour
        else:
            series.graphicalProperties.line.solidFill = colour
            series.graphicalProperties.line.width = 28575
            series.smooth = False
    ws.add_chart(chart, f"{get_column_letter(len(result.columns) + 2)}{HEADER_ROW}")


def _table_header(ws, row: int, labels: list[str]) -> None:
    for col, label in enumerate(labels, start=1):
        cell = ws.cell(row, col, label)
        cell.font, cell.fill = HEADER_FONT, HEADER_FILL


def _section(ws, row: int, text: str) -> None:
    ws.cell(row, 1, text).font = SECTION_FONT


def write_cover(ws, build: BuildResult) -> None:
    pack = build.pack
    ws.sheet_view.showGridLines = False
    ws["A1"] = pack["pack"] + (f": {build.burst_label}" if build.burst_label else "")
    ws["A1"].font = Font(bold=True, size=16, color=NAVY)
    ws["A2"] = pack.get("description", "")
    ws["A2"].font = NOTE_FONT

    failed = build.failed
    ws.merge_cells("A4:E4")
    banner = ws["A4"]
    if failed:
        banner.value = (f"{len(failed)} DATA CHECK{'S' if len(failed) > 1 else ''} FAILED: "
                        "read the Data checks table below before sending this pack")
        colour = "C00000"
    else:
        banner.value = f"All {len(build.checks)} data checks passed"
        colour = "2E7D32"
    banner.font = Font(bold=True, size=12, color="FFFFFF")
    banner.fill = PatternFill("solid", start_color=colour, end_color=colour)
    banner.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[4].height = 24

    row = 6
    _section(ws, row, "Run details")
    details = [("As-of date", build.as_of), ("Run at", build.run_at.strftime("%d-%b-%Y %H:%M:%S")),
               ("Database", build.database), ("Pack file", pack["_path"].name)]
    if build.burst_label:
        details.append(("Burst", build.burst_label))
    details += [("Rows returned", sum(len(r.rows) for r in build.results)),
                ("Query time", f"{sum(r.seconds for r in build.results):.2f} seconds")]
    for label, value in details:
        row += 1
        ws.cell(row, 1, label).font = BOLD
        cell = ws.cell(row, 2, value)
        cell.alignment = Alignment(horizontal="left")
        if isinstance(value, date):
            cell.number_format = "dd-mmm-yyyy"

    row += 2
    _section(ws, row, "Parameters used")
    row += 1
    _table_header(ws, row, ["Name", "Value", "Source"])
    for name, value, source in build.used:
        row += 1
        ws.cell(row, 1, f":{name}")
        cell = ws.cell(row, 2, value)
        cell.alignment = Alignment(horizontal="left")
        if isinstance(value, date):
            cell.number_format = "dd-mmm-yyyy"
        ws.cell(row, 3, source)

    row += 2
    _section(ws, row, "Contents")
    row += 1
    _table_header(ws, row, ["Sheet", "Title", "Rows", "Seconds", "Checks"])
    for result in build.results:
        row += 1
        mine = [c for c in build.checks if c.sheet == result.spec["sheet"]]
        bad = [c for c in mine if not c.passed]
        _link(ws.cell(row, 1), result.spec["sheet"], result.spec["sheet"])
        ws.cell(row, 2, fill(result.spec.get("title", result.spec["sheet"]), build.values, "title"))
        ws.cell(row, 3, len(result.rows)).number_format = "#,##0"
        ws.cell(row, 4, round(result.seconds, 3)).number_format = "0.000"
        status = ws.cell(row, 5, f"{len(bad)} FAILED" if bad else (f"{len(mine)} passed" if mine else "none"))
        if bad:
            status.font = Font(bold=True, color="C00000")
    row += 1
    _link(ws.cell(row, 1), "Run Log", "Run Log")
    ws.cell(row, 2, "Each query with rows, seconds and status")

    row += 2
    _section(ws, row, "Data checks")
    row += 1
    _table_header(ws, row, ["Sheet", "Check", "Result", "Detail"])
    for check in sorted(build.checks, key=lambda c: c.passed):      # failures first
        row += 1
        ws.cell(row, 1, check.sheet)
        ws.cell(row, 2, check.check)
        result = ws.cell(row, 3, "PASS" if check.passed else "FAIL")
        result.font = Font(bold=True, color="006100" if check.passed else "9C0006")
        if not check.passed:
            background = RULE_COLOURS["red"][0]
            for col in range(1, 5):
                ws.cell(row, col).fill = PatternFill("solid", start_color=background, end_color=background)
        ws.cell(row, 4, check.detail)

    for column, width in zip("ABCDE", (26, 60, 26, 12, 14)):
        ws.column_dimensions[column].width = width


def write_run_log(ws, build: BuildResult) -> None:
    ws["A1"] = "Run log"
    ws["A1"].font = TITLE_FONT
    _link(ws["A2"], "Cover", "<< Back to cover")
    labels = ["Query", "Sheet", "Rows", "Seconds", "Status"]
    for col, label in enumerate(labels, start=1):
        cell = ws.cell(HEADER_ROW, col, label)
        cell.font, cell.fill = HEADER_FONT, HEADER_FILL
    for r, entry in enumerate(build.log, start=FIRST_ROW):
        for col, key in enumerate(["query", "sheet", "rows", "seconds", "status"], start=1):
            ws.cell(r, col, entry[key])
    for column, width in zip("ABCDE", (30, 26, 10, 10, 10)):
        ws.column_dimensions[column].width = width
    ws.freeze_panes = f"A{FIRST_ROW}"


def write_workbook(build: BuildResult) -> Path:
    workbook = Workbook()
    cover = workbook.active
    cover.title = "Cover"
    for result in build.results:
        write_data_sheet(workbook.create_sheet(result.spec["sheet"]), result, build)
    write_run_log(workbook.create_sheet("Run Log"), build)
    write_cover(cover, build)
    build.workbook.parent.mkdir(parents=True, exist_ok=True)
    try:
        workbook.save(build.workbook)
    except PermissionError:
        raise PackError(f"Cannot write {build.workbook}: is it open in Excel?") from None
    return build.workbook


def append_run_log(folder: Path, build: BuildResult, status_note: str = "") -> Path:
    """Append this run's queries to run_log.csv, so there is a history across runs."""
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / "run_log.csv"
    new = not path.exists()
    with path.open("a", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        if new:
            writer.writerow(["run_at", "pack", "burst", "query", "rows", "seconds", "status", "message"])
        for entry in build.log:
            writer.writerow([build.run_at.isoformat(timespec="seconds"), build.pack["pack"], build.burst_label,
                             entry["query"], entry["rows"], entry["seconds"], entry["status"],
                             entry["message"] or status_note])
    return path


# --------------------------------------------------------------------------------------
# Command line
# --------------------------------------------------------------------------------------

def _shown(path: Path) -> str:
    try:
        return str(path.resolve().relative_to(Path.cwd()))
    except ValueError:
        return str(path)


def print_build(build: BuildResult) -> None:
    print("\nParameters")
    for name, value, source in build.used:
        print(f"  {name:<18} {_parameter_text(value):<14} {source}")
    print("\nQueries")
    for entry in build.log:
        count = entry["rows"]
        rows = f"{count:>5} row{'s' if count != 1 else ' '}" if count != "" else " " * 10
        print(f"  {entry['query']:<30} {rows}  {entry['seconds']:6.3f} s  {entry['status']}")
    passed = len(build.checks) - len(build.failed)
    print(f"\nChecks: {passed} passed, {len(build.failed)} failed")
    for check in build.failed:
        print(f"  FAILED  {check.sheet}: {check.check}\n          {check.detail}")


def print_keywords(as_of: date) -> None:
    print(f"Date keywords for as-of {as_of:%d-%b-%Y} (reporting month = the month before)\n")
    print(f"  {'range keyword':<22} {'_start':<12} {'_end':<12}")
    for name, (start, end) in date_ranges(as_of).items():
        print(f"  {name:<22} {start:%Y-%m-%d}   {end:%Y-%m-%d}")
    print("\n  as_of                  " + as_of.isoformat())
    print("\nUse a range keyword as a parameter value (period: last_month gives :period_start and\n"
          ":period_end) or a single date as <keyword>_start / <keyword>_end (fy_start, last_month_end).")


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Turn a folder of SQL files and a YAML report pack into a formatted Excel pack.")
    parser.add_argument("pack", nargs="?", type=Path, default=DEFAULT_PACK,
                        help="report pack YAML (default: packs/month_end.yaml)")
    parser.add_argument("--as-of", type=date.fromisoformat,
                        help="run date the keywords are worked out from (default: the pack's as_of, else today)")
    parser.add_argument("--param", action="append", default=[], metavar="NAME=VALUE",
                        help="override a pack parameter; repeat for more than one")
    parser.add_argument("--database", help="connection string that replaces the pack's (sqlite:///..., "
                                           "postgresql://..., mssql://...)")
    parser.add_argument("--output", type=Path, help="workbook to write (single run only)")
    parser.add_argument("--burst", action="store_true", help="one workbook per value of the pack's burst parameter")
    parser.add_argument("--burst-values", help="comma-separated burst values instead of the pack's list or query")
    parser.add_argument("--strict", action="store_true", help="stop without writing a workbook if any check fails")
    parser.add_argument("--keywords", action="store_true", help="print the date keywords for the as-of date and exit")
    return parser.parse_args(argv)


def _parse_overrides(pairs: list[str]) -> dict[str, str]:
    overrides = {}
    for pair in pairs:
        name, separator, value = pair.partition("=")
        if not separator or not name.strip():
            raise PackError(f"--param '{pair}' should look like name=value")
        overrides[name.strip()] = value
    return overrides


def _log_folder(pack: dict, output: Path | None) -> Path:
    if output:
        return output.parent
    pattern = Path(pack.get("output", "output/x.xlsx")).parent
    return pack["_base"] / pattern if "{" not in str(pattern) else pack["_base"]


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    started = time.perf_counter()
    pack = None
    try:
        pack = load_pack(args.pack)
        as_of = args.as_of or pack.get("as_of") or date.today()
        if isinstance(as_of, str):
            as_of = date.today() if as_of == "today" else _coerce("as_of", as_of, date.today())
        if args.keywords:
            print_keywords(as_of)
            return 0
        overrides = _parse_overrides(args.param)
        print(f"SQL Report Factory: {pack['pack']}")
        print(f"  pack {_shown(pack['_path'])}, as of {as_of:%d-%b-%Y}, "
              f"database {mask_password(args.database or pack['database'])}")

        if not args.burst:
            build = build_pack(pack, as_of, overrides, database=args.database, output=args.output, strict=args.strict)
            print_build(build)
            append_run_log(build.workbook.parent, build)
            print(f"\nWorkbook: {_shown(build.workbook)} "
                  f"({len(build.results)} report sheets + cover + run log)")
        else:
            if not pack.get("burst"):
                raise PackError("--burst needs a 'burst' section in the pack")
            if args.output:
                raise PackError("--output names one file; in burst mode file names come from the pack's burst output")
            parameter = pack["burst"]["parameter"]
            values = ([v.strip() for v in args.burst_values.split(",") if v.strip()] if args.burst_values
                      else burst_values(pack, as_of, args.database))
            if not values:
                raise PackError("burst: no values to run")
            preview, _ = resolve_parameters(pack["parameters"], overrides, as_of)
            preview["pack_slug"] = slug(pack["pack"]).lower()
            paths = burst_file_names(pack["burst"]["output"], parameter, values, preview, pack["_base"])
            print(f"\nBurst on {parameter}: {len(values)} workbooks")
            failed_total = 0
            for number, (value, path) in enumerate(zip(values, paths), start=1):
                label = f"{parameter} = {value} ({number} of {len(values)})"
                build = build_pack(pack, as_of, overrides, database=args.database, output=path,
                                   strict=args.strict, burst=(parameter, value), burst_label=label)
                append_run_log(path.parent, build)
                rows = sum(len(r.rows) for r in build.results)
                failed_total += len(build.failed)
                state = "all checks passed" if not build.failed else f"{len(build.failed)} check(s) FAILED"
                print(f"  {str(value):<12} {rows:>5} rows  {state:<22} -> {_shown(path)}")
                for check in build.failed:
                    print(f"      FAILED  {check.sheet}: {check.detail}")
        print(f"Time taken: {time.perf_counter() - started:.1f} s")
        return 0
    except QueryError as exc:
        sys.stdout.flush()
        print(f"\nQuery failed: {exc}", file=sys.stderr)
        build = getattr(exc, "build", None)
        if build is not None:
            append_run_log(_log_folder(pack, args.output), build)
        return 1
    except StrictStop as exc:
        build = exc.build
        print_build(build)
        append_run_log(_log_folder(pack, args.output), build, status_note="stopped by --strict")
        sys.stdout.flush()
        print(f"\nSTOPPED: {exc}", file=sys.stderr)
        return 2
    except PackError as exc:
        sys.stdout.flush()
        print(f"\nPack error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
