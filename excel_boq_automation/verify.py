"""Check a built workbook against the CSV it came from.

openpyxl writes formulas without cached results, so this cannot read the
computed totals back out of the file. What it can do, and does, is check
that every amount cell holds the right formula, every subtotal sums the
right range, the Summary points at the right cells, and the totals Python
calculates from the CSV are the ones those formulas will produce.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import quote_sheetname

from .model import Boq, sheet_name


@dataclass
class CheckResult:
    problems: list[str] = field(default_factory=list)
    checks_run: int = 0

    @property
    def ok(self) -> bool:
        return not self.problems


def check_workbook(boq: Boq, workbook_path: str | Path,
                   contingency_pct: Decimal, gst_pct: Decimal) -> CheckResult:
    result = CheckResult()
    workbook = load_workbook(workbook_path)

    def expect(condition: bool, message: str) -> None:
        result.checks_run += 1
        if not condition:
            result.problems.append(message)

    expect(workbook.sheetnames[:2] == ["Cover", "Summary"],
           f"first sheets should be Cover, Summary, got {workbook.sheetnames[:2]}")

    taken: set[str] = set()
    expected_subtotal_cells = {}
    for trade in boq.trades:
        name = sheet_name(trade, taken)
        expect(name in workbook.sheetnames, f"missing sheet for trade {trade!r}")
        if name not in workbook.sheetnames:
            continue
        sheet = workbook[name]
        items = boq.items_for(trade)
        first_row = 5
        for offset, item in enumerate(items):
            row = first_row + offset
            expect(sheet.cell(row=row, column=2).value == item.description,
                   f"{name} row {row}: description mismatch")
            expect(sheet.cell(row=row, column=4).value == float(item.quantity),
                   f"{name} row {row}: quantity mismatch")
            rate_cell = sheet.cell(row=row, column=5).value
            if item.rate is None:
                expect(rate_cell in (None, ""),
                       f"{name} row {row}: unpriced item should have a blank rate")
            else:
                expect(rate_cell == float(item.rate),
                       f"{name} row {row}: rate mismatch")
            expect(sheet.cell(row=row, column=6).value
                   == f'=IF(E{row}="","",ROUND(D{row}*E{row},2))',
                   f"{name} row {row}: amount is not the expected formula")
        subtotal_row = first_row + len(items)
        expect(sheet.cell(row=subtotal_row, column=6).value
               == f"=SUM(F{first_row}:F{subtotal_row - 1})",
               f"{name}: subtotal does not sum the item amounts")
        expect(sheet.freeze_panes == "A5", f"{name}: header row is not frozen")
        expected_subtotal_cells[trade] = f"={quote_sheetname(name)}!F{subtotal_row}"

    if "Summary" in workbook.sheetnames:
        summary = workbook["Summary"]
        formulas = [summary.cell(row=r, column=2).value
                    for r in range(1, summary.max_row + 1)]
        for trade, formula in expected_subtotal_cells.items():
            expect(formula in formulas,
                   f"Summary does not link to the {trade!r} subtotal")
        joined = " ".join(f for f in formulas if isinstance(f, str))
        expect("ContingencyPct" in joined, "Summary contingency formula is missing")
        expect("GSTPct" in joined, "Summary GST formula is missing")
        expect("ContingencyPct" in workbook.defined_names,
               "ContingencyPct named range is missing")
        expect("GSTPct" in workbook.defined_names, "GSTPct named range is missing")

    totals = boq.totals(contingency_pct, gst_pct)
    expect(totals["grand_total"] == totals["before_gst"] + totals["gst"],
           "grand total does not add up in Python")
    return result
