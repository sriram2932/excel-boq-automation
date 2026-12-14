"""Build the priced BOQ workbook with openpyxl.

Layout: a Cover sheet, a Summary sheet, then one sheet per trade.
Every amount is a live Excel formula, never a pasted value, so changing a
quantity or a rate in Excel flows through to the grand total. The only
pasted numbers are the quantities and rates from the CSV, and the two
percentage inputs on the Summary sheet.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import quote_sheetname
from openpyxl.workbook.defined_name import DefinedName

from .model import Boq, sheet_name
from .words import money_in_words

MONEY = '#,##0.00'
MONEY_SGD = '"SGD" #,##0.00'
QTY = '#,##0.00'
PCT = '0.00"%"'

HEADER_FILL = PatternFill("solid", fgColor="1F4E5F")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, size=16, color="1F4E5F")
SUBTITLE_FONT = Font(name="Calibri", size=11, color="595959")
BOLD = Font(name="Calibri", bold=True, size=11)
NORMAL = Font(name="Calibri", size=11)
SMALL = Font(name="Calibri", size=10, color="595959")
WARN_FONT = Font(name="Calibri", bold=True, size=11, color="B00020")
TOTAL_FILL = PatternFill("solid", fgColor="DDEBF0")
INPUT_FILL = PatternFill("solid", fgColor="FFF4CC")
THIN = Side(style="thin", color="B4C6CC")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
TOP_RULE = Border(top=Side(style="medium", color="1F4E5F"))


@dataclass
class BuildResult:
    path: Path
    trade_sheets: dict[str, str]  # trade name -> sheet name
    subtotal_rows: dict[str, int]  # trade name -> row of its subtotal cell
    totals: dict[str, Decimal]


def _style_header_row(sheet, row: int, columns: int) -> None:
    for col in range(1, columns + 1):
        cell = sheet.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def _print_setup(sheet, landscape: bool = False) -> None:
    sheet.page_setup.orientation = "landscape" if landscape else "portrait"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_margins.left = sheet.page_margins.right = 0.5
    sheet.page_margins.top = sheet.page_margins.bottom = 0.6
    sheet.oddFooter.center.text = "Page &P of &N"
    sheet.oddFooter.center.size = 9


def _build_trade_sheet(workbook, trade: str, name: str, items, project: str) -> int:
    """One trade sheet. Returns the row holding the subtotal."""
    sheet = workbook.create_sheet(name)
    widths = {"A": 10, "B": 62, "C": 10, "D": 14, "E": 16, "F": 18, "G": 14}
    for column, width in widths.items():
        sheet.column_dimensions[column].width = width

    sheet["A1"] = project
    sheet["A1"].font = SUBTITLE_FONT
    sheet["A2"] = trade
    sheet["A2"].font = TITLE_FONT
    headers = ["Item", "Description", "Unit", "Quantity", "Rate (SGD)",
               "Amount (SGD)", "Status"]
    header_row = 4
    for col, header in enumerate(headers, start=1):
        sheet.cell(row=header_row, column=col, value=header)
    _style_header_row(sheet, header_row, len(headers))
    sheet.row_dimensions[header_row].height = 30

    row = header_row + 1
    first_item_row = row
    for item in items:
        sheet.cell(row=row, column=1, value=item.ref).alignment = Alignment(
            horizontal="center")
        desc = sheet.cell(row=row, column=2, value=item.description)
        desc.alignment = Alignment(wrap_text=True, vertical="top")
        sheet.cell(row=row, column=3, value=item.unit).alignment = Alignment(
            horizontal="center")
        qty = sheet.cell(row=row, column=4, value=float(item.quantity))
        qty.number_format = QTY
        rate = sheet.cell(row=row, column=5)
        if item.rate is not None:
            rate.value = float(item.rate)
        rate.number_format = MONEY
        rate.fill = INPUT_FILL
        amount = sheet.cell(row=row, column=6)
        amount.value = f'=IF(E{row}="","",ROUND(D{row}*E{row},2))'
        amount.number_format = MONEY
        status = sheet.cell(row=row, column=7)
        status.value = f'=IF(E{row}="","Unpriced","")'
        status.font = WARN_FONT
        status.alignment = Alignment(horizontal="center")
        for col in range(1, 8):
            cell = sheet.cell(row=row, column=col)
            if col != 7:
                cell.font = NORMAL
            cell.border = BORDER
        row += 1
    last_item_row = row - 1

    sheet.cell(row=row, column=2, value=f"Subtotal, {trade}").font = BOLD
    subtotal = sheet.cell(row=row, column=6)
    subtotal.value = f"=SUM(F{first_item_row}:F{last_item_row})"
    subtotal.number_format = MONEY_SGD
    subtotal.font = BOLD
    for col in range(1, 8):
        cell = sheet.cell(row=row, column=col)
        cell.fill = TOTAL_FILL
        cell.border = TOP_RULE
    sheet.cell(row=row + 2, column=2,
               value="Yellow cells are rates you can edit. Amounts are formulas.").font = SMALL

    sheet.freeze_panes = f"A{header_row + 1}"
    sheet.auto_filter.ref = f"A{header_row}:G{last_item_row}"
    sheet.print_title_rows = f"{header_row}:{header_row}"
    _print_setup(sheet, landscape=True)
    return row


def build_workbook(
    boq: Boq,
    out_path: str | Path,
    project: str = "Priced bill of quantities",
    contingency_pct: Decimal = Decimal("5"),
    gst_pct: Decimal = Decimal("9"),
    on_date: date | None = None,
) -> BuildResult:
    on_date = on_date or date.today()
    totals = boq.totals(contingency_pct, gst_pct)
    workbook = Workbook()

    # Trade sheets first, so the Summary can point at their subtotals.
    taken: set[str] = set()
    trade_sheets: dict[str, str] = {}
    subtotal_rows: dict[str, int] = {}
    for trade in boq.trades:
        name = sheet_name(trade, taken)
        trade_sheets[trade] = name
        subtotal_rows[trade] = _build_trade_sheet(
            workbook, trade, name, boq.items_for(trade), project
        )

    summary = workbook.create_sheet("Summary", 0)
    cover = workbook.create_sheet("Cover", 0)
    # Drop the default sheet openpyxl started with.
    if "Sheet" in workbook.sheetnames:
        del workbook["Sheet"]

    # --- Summary -------------------------------------------------------
    summary.column_dimensions["A"].width = 52
    summary.column_dimensions["B"].width = 20
    summary.column_dimensions["C"].width = 44
    summary["A1"] = project
    summary["A1"].font = SUBTITLE_FONT
    summary["A2"] = "Summary"
    summary["A2"].font = TITLE_FONT
    for col, header in enumerate(["Section", "Amount (SGD)", "Notes"], start=1):
        summary.cell(row=4, column=col, value=header)
    _style_header_row(summary, 4, 3)

    row = 5
    first_trade_row = row
    for trade in boq.trades:
        summary.cell(row=row, column=1, value=trade).font = NORMAL
        cell = summary.cell(row=row, column=2)
        cell.value = (
            f"={quote_sheetname(trade_sheets[trade])}!F{subtotal_rows[trade]}"
        )
        cell.number_format = MONEY
        cell.font = NORMAL
        unpriced = sum(1 for i in boq.items_for(trade) if i.rate is None)
        if unpriced:
            note = summary.cell(
                row=row, column=3,
                value=f"{unpriced} unpriced item(s) not in this subtotal")
            note.font = WARN_FONT
        for col in range(1, 4):
            summary.cell(row=row, column=col).border = BORDER
        row += 1
    last_trade_row = row - 1

    def total_row(label: str, formula: str, note: str = "", bold: bool = False,
                  fill=None) -> int:
        nonlocal row
        summary.cell(row=row, column=1, value=label).font = BOLD if bold else NORMAL
        cell = summary.cell(row=row, column=2, value=formula)
        cell.number_format = MONEY_SGD if bold else MONEY
        cell.font = BOLD if bold else NORMAL
        if note:
            summary.cell(row=row, column=3, value=note).font = SMALL
        for col in range(1, 4):
            c = summary.cell(row=row, column=col)
            c.border = BORDER
            if fill:
                c.fill = fill
        row += 1
        return row - 1

    subtotal_row = total_row(
        "Subtotal", f"=SUM(B{first_trade_row}:B{last_trade_row})", bold=True,
        fill=TOTAL_FILL)

    contingency_row = total_row(
        "Contingency", f"=ROUND(B{subtotal_row}*ContingencyPct/100,2)",
        note="Rate in the inputs below")
    before_row = total_row(
        "Total before GST", f"=B{subtotal_row}+B{contingency_row}", bold=True)
    gst_row = total_row(
        "GST", f"=ROUND(B{before_row}*GSTPct/100,2)", note="Rate in the inputs below")
    grand_row = total_row(
        "Grand total", f"=B{before_row}+B{gst_row}", bold=True, fill=TOTAL_FILL)
    # Percentage inputs sit below the totals, named so formulas stay readable.
    input_row = row + 2
    summary.cell(row=input_row, column=1, value="Inputs (yellow cells)").font = BOLD
    summary.cell(row=input_row + 1, column=1, value="Contingency").font = NORMAL
    contingency_cell = summary.cell(row=input_row + 1, column=2,
                                    value=float(contingency_pct))
    contingency_cell.number_format = PCT
    contingency_cell.fill = INPUT_FILL
    summary.cell(row=input_row + 2, column=1, value="GST").font = NORMAL
    gst_cell = summary.cell(row=input_row + 2, column=2, value=float(gst_pct))
    gst_cell.number_format = PCT
    gst_cell.fill = INPUT_FILL
    summary.cell(row=input_row + 3, column=1,
                 value="Change a yellow cell and every total updates.").font = SMALL
    workbook.defined_names["ContingencyPct"] = DefinedName(
        name="ContingencyPct",
        attr_text=f"Summary!${contingency_cell.column_letter}${contingency_cell.row}")
    workbook.defined_names["GSTPct"] = DefinedName(
        name="GSTPct",
        attr_text=f"Summary!${gst_cell.column_letter}${gst_cell.row}")


    summary.freeze_panes = "A5"
    _print_setup(summary)

    # --- Cover ---------------------------------------------------------
    cover.column_dimensions["A"].width = 28
    cover.column_dimensions["B"].width = 72
    cover["A2"] = project
    cover["A2"].font = Font(name="Calibri", bold=True, size=20, color="1F4E5F")
    cover["A3"] = "Priced bill of quantities"
    cover["A3"].font = Font(name="Calibri", size=13, color="595959")
    lines = [
        ("Date", on_date.strftime("%d %B %Y")),
        ("Sections", ", ".join(boq.trades)),
        ("Items", str(len(boq.items))),
        ("Unpriced items", str(len(boq.unpriced))),
    ]
    row = 5
    for label, value in lines:
        cover.cell(row=row, column=1, value=label).font = BOLD
        cell = cover.cell(row=row, column=2, value=value)
        cell.font = NORMAL
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        row += 1
    row += 1
    cover.cell(row=row, column=1, value="Grand total").font = BOLD
    grand = cover.cell(row=row, column=2, value=f"=Summary!B{grand_row}")
    grand.number_format = MONEY_SGD
    grand.font = Font(name="Calibri", bold=True, size=14, color="1F4E5F")
    row += 1
    cover.cell(row=row, column=1, value="In words").font = BOLD
    words = cover.cell(row=row, column=2, value=money_in_words(totals["grand_total"]))
    words.font = NORMAL
    words.alignment = Alignment(wrap_text=True, vertical="top")
    cover.row_dimensions[row].height = 45
    row += 2
    cover.cell(
        row=row, column=1,
        value="How to use this file").font = BOLD
    notes = [
        "Each trade has its own sheet. Rates are yellow and safe to edit.",
        "Amounts, subtotals and the grand total are formulas, so they update on their own.",
        "Contingency and GST rates are yellow inputs on the Summary sheet.",
        "An item with no rate shows as Unpriced and stays out of the totals.",
        "The total in words is written when the file is built. If you change rates, "
        "rebuild the file or update that line by hand.",
    ]
    for note in notes:
        row += 1
        cell = cover.cell(row=row, column=2, value="- " + note)
        cell.font = NORMAL
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        cover.row_dimensions[row].height = 30
    _print_setup(cover)
    cover.sheet_properties.pageSetUpPr.fitToPage = True

    workbook.active = workbook.index(cover)
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(out_path)
    return BuildResult(path=out_path, trade_sheets=trade_sheets,
                       subtotal_rows=subtotal_rows, totals=totals)
