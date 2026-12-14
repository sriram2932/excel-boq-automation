"""Rebuild the example workbook and totals file from the sample CSV."""

import sys
from datetime import date
from decimal import Decimal
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from excel_boq_automation.builder import build_workbook
from excel_boq_automation.model import load_csv
from excel_boq_automation.words import money_in_words

PROJECT = "Proposed 4-storey residential block, 48 units (sample)"


def main() -> None:
    boq = load_csv(ROOT / "data" / "sample_boq.csv")
    result = build_workbook(
        boq, ROOT / "examples" / "sample_priced_boq.xlsx", project=PROJECT,
        contingency_pct=Decimal("5"), gst_pct=Decimal("9"),
        on_date=date(2026, 12, 14))
    totals = result.totals
    lines = [PROJECT, ""]
    for trade in boq.trades:
        lines.append(f"{trade:<40} SGD {boq.subtotal(trade):>14,.2f}")
    lines += [
        f"{'Subtotal':<40} SGD {totals['subtotal']:>14,.2f}",
        f"{'Contingency 5%':<40} SGD {totals['contingency']:>14,.2f}",
        f"{'Total before GST':<40} SGD {totals['before_gst']:>14,.2f}",
        f"{'GST 9%':<40} SGD {totals['gst']:>14,.2f}",
        f"{'Grand total':<40} SGD {totals['grand_total']:>14,.2f}",
        "",
        money_in_words(totals["grand_total"]),
        "One item (5.06, kitchen cabinets) is unpriced and not in these totals.",
    ]
    (ROOT / "examples" / "sample_totals.txt").write_text(
        "\n".join(lines) + "\n", encoding="utf-8")
    print(f"Wrote examples/sample_priced_boq.xlsx and examples/sample_totals.txt")
    print(f"Grand total SGD {totals['grand_total']:,.2f}")


if __name__ == "__main__":
    main()
