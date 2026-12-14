"""Draw the README pictures from the same query results the report pack uses.

    images/region_vs_target.png   target vs actual by region for the reporting month
    images/monthly_trend.png      net sales for the twelve months to the reporting month
    images/cover_preview.png      a drawing of the workbook's cover sheet, read back from the .xlsx

Excel is not needed: the charts are drawn with matplotlib and the cover preview is drawn
from the cell values with openpyxl. The preview is a picture of the content, not a
screenshot of Excel.

Usage:
    python make_readme_images.py

Author : Swaminathan Narayanan
Repo   : https://github.com/Swami529796/sql-report-factory
"""
from __future__ import annotations

from datetime import date, datetime
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib.patches import Rectangle  # noqa: E402
from matplotlib.ticker import FuncFormatter  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

import report_factory as rf  # noqa: E402

HERE = Path(__file__).parent
IMAGES = HERE / "images"
AS_OF = date(2026, 12, 1)
NAVY, LIGHT_BLUE, AMBER, GREY = "#1F4E78", "#9DB7D5", "#E08A00", "#595959"


def lakh(value: float, _=None) -> str:
    return f"{value / 1e5:,.0f} L"


def style(ax) -> None:
    ax.spines[["top", "right"]].set_visible(False)
    ax.spines[["left", "bottom"]].set_color("#BFBFBF")
    ax.tick_params(colors=GREY)
    ax.grid(axis="y", color="#E5E5E5", linewidth=0.8)
    ax.set_axisbelow(True)


def region_chart(result: rf.QueryResult, month: str) -> None:
    rows = [dict(zip(result.columns, row)) for row in result.rows]
    missed = [r for r in rows if r["achievement_pct"] < 1]
    worst = min(rows, key=lambda r: r["achievement_pct"])
    title = (f"{month}: {len(rows) - len(missed)} of {len(rows)} regions met target; "
             f"{worst['region']} reached only {worst['achievement_pct']:.0%}")
    fig, ax = plt.subplots(figsize=(9, 4.8))
    x = range(len(rows))
    ax.bar([i - 0.2 for i in x], [r["target"] for r in rows], 0.38, color=LIGHT_BLUE, label="Target")
    ax.bar([i + 0.2 for i in x], [r["net_after_returns"] for r in rows], 0.38, color=NAVY,
           label="Actual (net of returns)")
    for i, r in enumerate(rows):
        colour = NAVY if r["achievement_pct"] >= 1 else AMBER
        ax.text(i + 0.2, r["net_after_returns"] * 1.015, f"{r['achievement_pct']:.0%}", ha="center",
                va="bottom", fontsize=10, color=colour, fontweight="bold")
    ax.set_xticks(list(x), [r["region"] for r in rows])
    ax.yaxis.set_major_formatter(FuncFormatter(lakh))
    ax.set_ylabel("Rs lakh", color=GREY)
    ax.set_title(title, loc="left", fontsize=12, color="#222222")
    ax.legend(frameon=False, loc="upper left")
    style(ax)
    fig.text(0.01, 0.01, "Percentages = actual / target. Source: region_vs_target.sql on the sample database.",
             fontsize=8, color=GREY)
    fig.tight_layout(rect=(0, 0.03, 1, 1))
    fig.savefig(IMAGES / "region_vs_target.png", dpi=150)
    plt.close(fig)


def trend_chart(result: rf.QueryResult) -> None:
    months = [datetime.strptime(m, "%Y-%m") for m in result.values("month")]
    sales = result.values("net_sales")
    peak = max(range(len(sales)), key=sales.__getitem__)
    low = min(range(len(sales)), key=sales.__getitem__)
    title = (f"Net sales peaked in {months[peak]:%B %Y} at Rs {sales[peak] / 1e7:.2f} crore; "
             f"lowest in {months[low]:%B %Y}")
    fig, ax = plt.subplots(figsize=(9, 4.2))
    ax.plot(months, sales, color=NAVY, linewidth=2, marker="o", markersize=5)
    for index, colour in ((peak, NAVY), (low, AMBER)):
        ax.annotate(f"Rs {sales[index] / 1e7:.2f} cr", (months[index], sales[index]), textcoords="offset points",
                    xytext=(0, 9 if index == peak else -16), ha="center", fontsize=9, color=colour)
    ax.set_xticks(months, [f"{m:%b}\n{m:%y}" if m.month in (1, 12) or m == months[0] else f"{m:%b}" for m in months])
    ax.yaxis.set_major_formatter(FuncFormatter(lakh))
    ax.set_ylim(0, max(sales) * 1.15)
    ax.set_ylabel("Rs lakh", color=GREY)
    ax.set_title(title, loc="left", fontsize=12, color="#222222")
    style(ax)
    fig.tight_layout()
    fig.savefig(IMAGES / "monthly_trend.png", dpi=150)
    plt.close(fig)


def cover_preview(workbook_path: Path) -> None:
    """Draw the cover sheet's text and colours. Long tables are shortened so the picture stays readable."""
    ws = load_workbook(workbook_path)["Cover"]
    rows = [[c.value for c in row[:5]] for row in ws.iter_rows()]
    labels = [r[0] for r in rows]
    params = labels.index("Parameters used")
    contents = labels.index("Contents")
    checks = labels.index("Data checks")
    plan = list(range(0, 13)) + list(range(params, params + 6)) + ["..."]
    plan += list(range(contents, checks - 1)) + [None]
    for index in range(checks, checks + 5):
        plan.append(index)
        if rows[index][2] == "FAIL":
            plan.append(("detail", index))
    plan.append("...")

    def text(value) -> str:
        if isinstance(value, datetime):
            return f"{value:%d-%b-%Y}"
        if isinstance(value, float):
            return f"{value:.3f}"
        return "" if value is None else str(value)

    fig = plt.figure(figsize=(11, len(plan) * 0.27 + 0.6))
    ax = fig.add_axes((0, 0, 1, 1))
    ax.set_xlim(0, 11)
    ax.set_ylim(len(plan) + 1.2, -0.6)
    ax.axis("off")
    columns = [0.2, 2.6, 7.4, 8.3, 9.4]
    sections = {"Run details", "Parameters used", "Contents", "Data checks"}
    for y, item in enumerate(plan):
        if item is None:
            continue
        if item == "...":
            ax.text(columns[0], y, "...", color=GREY, fontsize=9, va="center")
            continue
        if isinstance(item, tuple):                                  # a failed check's detail, full width
            ax.add_patch(Rectangle((0.1, y - 0.5), 10.8, 0.92, color="#FFC7CE"))
            ax.text(columns[1], y, text(rows[item[1]][3]), fontsize=8.5, color="#9C0006", va="center")
            continue
        row = rows[item]
        first = text(row[0])
        if item == 0:
            ax.text(columns[0], y, first, fontsize=15, fontweight="bold", color=NAVY, va="center")
        elif item == 3:
            ax.add_patch(Rectangle((0.1, y - 0.45), 10.8, 0.9, color="#C00000"))
            ax.text(columns[0], y, first, fontsize=10.5, fontweight="bold", color="white", va="center")
        elif first in sections:
            ax.text(columns[0], y, first, fontsize=11, fontweight="bold", color=NAVY, va="center")
        elif first in ("Name", "Sheet"):
            ax.add_patch(Rectangle((0.1, y - 0.42), 10.8, 0.84, color=NAVY))
            for x, value in zip(columns, row):
                ax.text(x, y, text(value), fontsize=9, fontweight="bold", color="white", va="center")
        else:
            failed = text(row[2]) == "FAIL"
            if failed:
                ax.add_patch(Rectangle((0.1, y - 0.42), 10.8, 0.92, color="#FFC7CE"))
                row = row[:3]                                        # detail goes on the next line
            for x, value in zip(columns, row):
                value = text(value)
                if x == columns[1] and len(value) > 62:
                    value = value[:61] + "..."
                colour = {"FAIL": "#9C0006", "PASS": "#006100"}.get(value, "#222222")
                if value.endswith("FAILED"):
                    colour = "#C00000"
                bold = colour != "#222222"
                ax.text(x, y, value, fontsize=9, color=colour, va="center", fontweight="bold" if bold else None)
    ax.text(10.9, len(plan) + 0.7, "Preview drawn from the cover sheet's cells (not an Excel screenshot); "
            "long tables shortened", fontsize=8, color=GREY, ha="right", style="italic")
    fig.savefig(IMAGES / "cover_preview.png", dpi=130)
    plt.close(fig)


def main() -> None:
    IMAGES.mkdir(exist_ok=True)
    pack = rf.load_pack(HERE / "packs" / "month_end.yaml")
    build = rf.build_pack(pack, AS_OF)
    by_id = {r.spec["id"]: r for r in build.results}
    region_chart(by_id["region_vs_target"], f"{build.values['period_start']:%B %Y}")
    trend_chart(by_id["monthly_sales_summary"])
    cover_preview(build.workbook)
    print(f"Images written to {IMAGES.relative_to(HERE)}/ from {build.workbook.relative_to(HERE)}")


if __name__ == "__main__":
    main()
