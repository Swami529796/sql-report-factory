"""Tests for report_factory.py. Run with: python -m pytest"""
import sqlite3
import sys
from datetime import date, datetime
from pathlib import Path

import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import report_factory as rf  # noqa: E402

PACK = ROOT / "packs" / "month_end.yaml"
DATABASE = ROOT / "data" / "distributor.db"


def test_date_keywords_for_fixed_as_of_dates():
    k = rf.date_keywords(date(2026, 12, 14))            # run on 14 Dec -> reports November
    assert (k["last_month_start"], k["last_month_end"]) == (date(2026, 11, 1), date(2026, 11, 30))
    assert (k["month_to_date_start"], k["month_to_date_end"]) == (date(2026, 12, 1), date(2026, 12, 14))
    assert (k["same_month_last_year_start"], k["same_month_last_year_end"]) == (date(2025, 11, 1), date(2025, 11, 30))
    assert (k["fy_start"], k["fy_end"]) == (date(2026, 4, 1), date(2027, 3, 31))
    assert (k["last_12_months_start"], k["last_12_months_end"]) == (date(2025, 12, 1), date(2026, 11, 30))

    k = rf.date_keywords(date(2027, 1, 2))              # January: last month is in the previous year
    assert (k["last_month_start"], k["last_month_end"]) == (date(2026, 12, 1), date(2026, 12, 31))

    k = rf.date_keywords(date(2028, 3, 5))              # leap year February
    assert k["last_month_end"] == date(2028, 2, 29)
    assert k["same_month_last_year_end"] == date(2027, 2, 28)


def test_financial_year_turns_over_in_april():
    # Run on 1 April 2026: the pack reports March, the last month of FY 2025-26
    k = rf.date_keywords(date(2026, 4, 1))
    assert k["fy_start"] == date(2025, 4, 1)
    assert (k["fy_to_date_start"], k["fy_to_date_end"]) == (date(2025, 4, 1), date(2026, 3, 31))
    assert (k["last_fy_to_date_start"], k["last_fy_to_date_end"]) == (date(2024, 4, 1), date(2025, 3, 31))

    # Run on 1 May 2026: the pack reports April, the first month of FY 2026-27
    k = rf.date_keywords(date(2026, 5, 1))
    assert k["fy_start"] == date(2026, 4, 1)
    assert (k["fy_to_date_start"], k["fy_to_date_end"]) == (date(2026, 4, 1), date(2026, 4, 30))
    assert (k["last_fy_start"], k["last_fy_end"]) == (date(2025, 4, 1), date(2026, 3, 31))


def test_parameters_come_from_pack_then_command_line_then_keywords():
    defaults = {"period": "last_month", "cutoff": "fy_start", "region": "All", "top_n": 15}
    values, used = rf.resolve_parameters(defaults, {"region": "South", "top_n": "5"}, date(2026, 12, 1))
    assert (values["period_start"], values["period_end"]) == (date(2026, 11, 1), date(2026, 11, 30))
    assert values["cutoff"] == date(2026, 4, 1)
    assert values["region"] == "South" and values["top_n"] == 5          # "5" became a number
    assert ("region", "South", "command line") in used
    assert ("period_start", date(2026, 11, 1), "pack: last_month") in used

    values, _ = rf.resolve_parameters(defaults, {"period": "2026-10-01..2026-10-15"}, date(2026, 12, 1))
    assert (values["period_start"], values["period_end"]) == (date(2026, 10, 1), date(2026, 10, 15))

    with pytest.raises(rf.PackError, match="Unknown parameter"):
        rf.resolve_parameters(defaults, {"regoin": "South"}, date(2026, 12, 1))
    with pytest.raises(rf.PackError, match="date range"):             # a typo is not silently bound
        rf.resolve_parameters(defaults, {"period": "last_mnth"}, date(2026, 12, 1))


def test_values_are_bound_never_pasted_into_the_sql(tmp_path):
    db_file = tmp_path / "t.db"
    with sqlite3.connect(db_file) as connection:
        connection.execute("CREATE TABLE x (name TEXT)")
        connection.executemany("INSERT INTO x VALUES (?)", [("D'Souza Electricals",), ("Om Sai Traders",)])
    connection.close()
    sql = tmp_path / "q.sql"
    sql.write_text("-- :not_a_parameter in a comment\nSELECT name FROM x WHERE name = :name\n")

    db = rf.Database(f"sqlite:///{db_file.as_posix()}")
    _, rows = rf.run_query(db, sql, {"name": "'; DROP TABLE x; --"})
    assert rows == []                                                   # treated as a plain value
    _, rows = rf.run_query(db, sql, {"name": "D'Souza Electricals"})
    assert rows == [("D'Souza Electricals",)]                           # no quoting bug
    db.close()
    with sqlite3.connect(db_file) as connection:
        assert connection.execute("SELECT COUNT(*) FROM x").fetchone()[0] == 2
    connection.close()

    # For SQL Server and PostgreSQL the placeholders are converted, still never filled in
    text = "SELECT ':x' AS s, a::date FROM t WHERE r = :region AND d > :start AND p LIKE 'A%' AND q = :region"
    converted, names = rf.convert_placeholders(text, "qmark")
    assert converted == "SELECT ':x' AS s, a::date FROM t WHERE r = ? AND d > ? AND p LIKE 'A%' AND q = ?"
    assert names == ["region", "start", "region"]
    converted, _ = rf.convert_placeholders(text, "pyformat")
    assert "r = %(region)s AND d > %(start)s AND p LIKE 'A%%'" in converted


def test_failed_checks_are_reported_and_strict_stops(tmp_path):
    pack = rf.load_pack(PACK)
    with pytest.raises(rf.StrictStop) as stopped:
        rf.build_pack(pack, date(2026, 12, 1), strict=True)
    failed = {(c.sheet, c.check): c for c in stopped.value.build.failed}
    assert set(failed) == {("Returns", "returned_value reconciles with region_vs_target.credit_notes"),
                           ("Credit Note Exceptions", "no rows expected")}
    assert "difference -Rs 1,62,175.15" in failed[("Returns", "returned_value reconciles with "
                                                    "region_vs_target.credit_notes")].detail

    out = tmp_path / "strict.xlsx"
    assert rf.main([str(PACK), "--strict", "--output", str(out)]) == 2
    assert not out.exists()                                             # nothing to email by mistake

    # Reporting December 2024, the first month of data: the 12-month trend is short
    build = rf.build_pack(rf.load_pack(PACK), date(2025, 1, 6), output=tmp_path / "dec.xlsx")
    short = [c for c in build.failed if c.check == "at least 12 rows"]
    assert short and short[0].detail == "1 row returned"


def test_query_error_names_the_sql_file_and_line(tmp_path):
    (tmp_path / "bad.sql").write_text("SELECT region,\n       custmer_name\nFROM customers\nWHERE region = :region;\n")
    (tmp_path / "pack.yaml").write_text(
        f"pack: Test\ndatabase: sqlite:///{DATABASE.as_posix()}\nsql_folder: .\noutput: out.xlsx\n"
        "parameters: {region: All}\nsheets:\n  - query: bad.sql\n")
    pack = rf.load_pack(tmp_path / "pack.yaml")
    with pytest.raises(rf.QueryError) as error:
        rf.build_pack(pack, date(2026, 12, 1))
    assert error.value.line == 2
    assert str(error.value) == "bad.sql, line 2: no such column: custmer_name"
    assert error.value.build.log[-1]["status"] == "ERROR"

    (tmp_path / "bad.sql").write_text("SELECT region FROM customers\nWHERE region = :regoin;\n")
    with pytest.raises(rf.QueryError, match=r"bad.sql, line 2: parameter :regoin is not defined"):
        rf.build_pack(pack, date(2026, 12, 1))


def test_burst_file_names(tmp_path):
    values = {"pack_slug": "sales-pack", "period_end": date(2026, 11, 30)}
    pattern = "out/{pack_slug}_{region}_{period_end:%Y-%m}.xlsx"
    paths = rf.burst_file_names(pattern, "region", ["North", "West / Central", "D'Souza & Co"], values, tmp_path)
    assert [p.name for p in paths] == ["sales-pack_North_2026-11.xlsx", "sales-pack_West-Central_2026-11.xlsx",
                                       "sales-pack_D-Souza-Co_2026-11.xlsx"]
    assert all(p.parent == tmp_path / "out" for p in paths)
    with pytest.raises(rf.PackError, match="both give the file name"):
        rf.burst_file_names(pattern, "region", ["West Central", "West/Central"], values, tmp_path)


def test_end_to_end_pack_on_sample_data(tmp_path):
    out = tmp_path / "pack.xlsx"
    assert rf.main([str(PACK), "--as-of", "2026-12-01", "--output", str(out)]) == 0
    workbook = load_workbook(out)
    assert workbook.sheetnames == ["Cover", "Region vs Target", "Monthly Trend", "Top Customers", "Product Mix",
                                   "Returns", "Credit Note Exceptions", "Aged Receivables", "Year on Year", "Run Log"]

    cover = workbook["Cover"]
    assert cover["A4"].value.startswith("2 DATA CHECKS FAILED")
    rows = list(cover.iter_rows())
    labels = [row[0].value for row in rows]
    assert rows[labels.index(":period_start")][1].value == datetime(2026, 11, 1)
    contents = labels.index("Contents") + 2
    table = {row[0].value: row for row in rows[contents:contents + 8]}
    assert table["Region vs Target"][2].value == 4
    assert table["Monthly Trend"][2].value == 12
    assert table["Returns"][4].value == "1 FAILED"
    assert table["Region vs Target"][0].hyperlink.location == "'Region vs Target'!A1"

    # The totals row adds up to the same figure as a direct query of the database
    with sqlite3.connect(DATABASE) as connection:
        expected = connection.execute(
            "SELECT SUM(l.quantity * l.unit_price * (1 - l.discount_pct)) FROM invoices i "
            "JOIN invoice_lines l ON l.invoice_id = i.invoice_id "
            "WHERE i.invoice_date BETWEEN '2026-11-01' AND '2026-11-30'").fetchone()[0]
    connection.close()
    for sheet, header in (("Region vs Target", "Net Sales"), ("Product Mix", "Net Sales")):
        ws = workbook[sheet]
        column = [c.value for c in ws[4]].index(header) + 1
        letter = ws.cell(4, column).column_letter
        last = ws.max_row - 1
        assert ws.cell(ws.max_row, 1).value == "Total"
        assert ws.cell(ws.max_row, column).value == f"=SUM({letter}5:{letter}{last})"
        assert sum(ws.cell(r, column).value for r in range(5, last + 1)) == pytest.approx(expected, abs=0.05)

    assert workbook["Credit Note Exceptions"]["A5"].value == "CN/26-27/0073"
    assert (tmp_path / "run_log.csv").read_text(encoding="utf-8").count("\n") == 1 + 8
