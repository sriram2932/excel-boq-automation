"""Command line: build a workbook, check one, print totals, write a template."""

from __future__ import annotations

import argparse
import sys
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path

from .builder import build_workbook
from .model import BoqError, load_csv
from .verify import check_workbook
from .words import money_in_words

TEMPLATE = """trade,ref,description,unit,quantity,rate
Preliminaries,1.01,Site establishment and temporary facilities,item,1,45000.00
Substructure,2.01,Bored piles 600 mm diameter,m,420,185.50
Concrete works,3.01,Grade 32 concrete in suspended slabs,m3,180,168.00
Finishes,4.01,Ceramic floor tiles 600 x 600 mm,m2,900,
"""


def _pct(raw: str) -> Decimal:
    try:
        value = Decimal(raw)
    except InvalidOperation:
        raise argparse.ArgumentTypeError(f"{raw!r} is not a number") from None
    if value < 0 or value > 100:
        raise argparse.ArgumentTypeError("percentage must be between 0 and 100")
    return value


def _money(value: Decimal) -> str:
    return f"SGD {value:,.2f}"


def cmd_build(args) -> int:
    boq = load_csv(args.input)
    result = build_workbook(
        boq, args.output, project=args.project,
        contingency_pct=args.contingency, gst_pct=args.gst,
        on_date=date.fromisoformat(args.date) if args.date else None,
    )
    print(f"Wrote {result.path}")
    print(f"{len(boq.items)} items across {len(boq.trades)} trade sheet(s), "
          f"{len(boq.unpriced)} unpriced.")
    print(f"Grand total {_money(result.totals['grand_total'])} "
          f"(contingency {args.contingency}%, GST {args.gst}%).")
    return 0


def cmd_check(args) -> int:
    boq = load_csv(args.input)
    result = check_workbook(boq, args.workbook, args.contingency, args.gst)
    if result.ok:
        totals = boq.totals(args.contingency, args.gst)
        print(f"OK: {result.checks_run} checks passed. "
              f"Formulas will produce a grand total of {_money(totals['grand_total'])}.")
        return 0
    print(f"FAILED: {len(result.problems)} problem(s) in {result.checks_run} checks.")
    for problem in result.problems:
        print(f"- {problem}")
    return 1


def cmd_totals(args) -> int:
    boq = load_csv(args.input)
    totals = boq.totals(args.contingency, args.gst)
    for trade in boq.trades:
        print(f"{trade:<40} {_money(boq.subtotal(trade)):>18}")
    print(f"{'Subtotal':<40} {_money(totals['subtotal']):>18}")
    print(f"{'Contingency ' + str(args.contingency) + '%':<40} "
          f"{_money(totals['contingency']):>18}")
    print(f"{'Total before GST':<40} {_money(totals['before_gst']):>18}")
    print(f"{'GST ' + str(args.gst) + '%':<40} {_money(totals['gst']):>18}")
    print(f"{'Grand total':<40} {_money(totals['grand_total']):>18}")
    print(money_in_words(totals["grand_total"]))
    if boq.unpriced:
        print(f"Note: {len(boq.unpriced)} unpriced item(s) are not in these totals.")
    return 0


def cmd_template(args) -> int:
    path = Path(args.output)
    if path.exists() and not args.force:
        print(f"{path} already exists. Use --force to overwrite.", file=sys.stderr)
        return 2
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(TEMPLATE, encoding="utf-8")
    print(f"Wrote {path}")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="excel-boq-automation",
        description="Turn a priced BOQ CSV into a formatted Excel workbook "
                    "with live formulas.")
    sub = parser.add_subparsers(dest="command", required=True)

    def add_rates(p):
        p.add_argument("--contingency", type=_pct, default=Decimal("5"),
                       help="contingency percent (default 5)")
        p.add_argument("--gst", type=_pct, default=Decimal("9"),
                       help="GST percent (default 9, the Singapore rate)")

    build = sub.add_parser("build", help="build the workbook from a CSV")
    build.add_argument("input", help="BOQ CSV file")
    build.add_argument("-o", "--output", default="priced_boq.xlsx")
    build.add_argument("--project", default="Priced bill of quantities")
    build.add_argument("--date", help="date for the cover sheet, YYYY-MM-DD")
    add_rates(build)
    build.set_defaults(func=cmd_build)

    check = sub.add_parser("check", help="check a workbook against its CSV")
    check.add_argument("input", help="BOQ CSV file")
    check.add_argument("workbook", help="workbook built from that CSV")
    add_rates(check)
    check.set_defaults(func=cmd_check)

    totals = sub.add_parser("totals", help="print the totals without building")
    totals.add_argument("input", help="BOQ CSV file")
    add_rates(totals)
    totals.set_defaults(func=cmd_totals)

    template = sub.add_parser("template", help="write a starter CSV")
    template.add_argument("output", nargs="?", default="boq_template.csv")
    template.add_argument("--force", action="store_true")
    template.set_defaults(func=cmd_template)

    args = parser.parse_args(argv)
    try:
        return args.func(args)
    except BoqError as error:
        print(f"Error: {error}", file=sys.stderr)
        return 2
