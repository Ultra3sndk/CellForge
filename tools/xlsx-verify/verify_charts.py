#!/usr/bin/env python3
"""Independent verification that CellForge wrote real DrawingML charts.

openpyxl reads the workbook and checks that each expected chart kind is present
with the stated title. Exits 0 on success, 1 otherwise.
"""

from __future__ import annotations

import sys
from openpyxl import load_workbook
from openpyxl.chart import (
    AreaChart,
    BarChart,
    DoughnutChart,
    LineChart,
    PieChart,
    ScatterChart,
)

FAILURES: list[str] = []


def check(label: str, expected: object, actual: object) -> None:
    if expected != actual:
        FAILURES.append(f"{label}: expected {expected!r}, got {actual!r}")


def title_of(chart: object) -> str | None:
    title = getattr(chart, "title", None)
    if title is None:
        return None
    tx = getattr(title, "tx", None)
    rich = getattr(tx, "rich", None) if tx is not None else None
    paragraphs = getattr(rich, "p", None) if rich is not None else None
    if not paragraphs:
        return None
    parts: list[str] = []
    for paragraph in paragraphs:
        for run in getattr(paragraph, "r", None) or []:
            text = getattr(run, "t", None)
            if text:
                parts.append(text)
    return "".join(parts) or None


def main(path: str) -> int:
    workbook = load_workbook(path)
    sheet = workbook.active
    charts = list(sheet._charts)
    check("chart count", 7, len(charts))

    by_title = {title_of(chart): chart for chart in charts}
    for title, kind in [
        ("Title col", BarChart),
        ("Title bar", BarChart),
        ("Title line", LineChart),
        ("Title pie", PieChart),
        ("Title doughnut", DoughnutChart),
        ("Title area", AreaChart),
        ("Title scatter", ScatterChart),
    ]:
        chart = by_title.get(title)
        if chart is None:
            FAILURES.append(f"missing chart titled {title!r}; have {sorted(t for t in by_title if t)}")
            continue
        check(f"{title} type", kind, type(chart))
        if isinstance(chart, BarChart) and title == "Title col":
            check("col barDir", "col", chart.type)
        if isinstance(chart, BarChart) and title == "Title bar":
            check("bar barDir", "bar", chart.type)

    if FAILURES:
        for line in FAILURES:
            print(line)
        return 1
    print(f"ok: {len(charts)} charts verified by openpyxl")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("usage: verify_charts.py <workbook.xlsx>", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
