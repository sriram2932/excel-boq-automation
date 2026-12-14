import sys
import tempfile
import unittest
from datetime import date
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from openpyxl import load_workbook

from excel_boq_automation.builder import build_workbook
from excel_boq_automation.model import load_csv
from excel_boq_automation.verify import check_workbook

ROOT = Path(__file__).resolve().parent.parent
SAMPLE = ROOT / "data" / "sample_boq.csv"


class BuilderTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.boq = load_csv(SAMPLE)
        cls.tmp = tempfile.TemporaryDirectory()
        cls.out = Path(cls.tmp.name) / "sample.xlsx"
        cls.result = build_workbook(
            cls.boq, cls.out, project="Test project",
            contingency_pct=Decimal("5"), gst_pct=Decimal("9"),
            on_date=date(2026, 12, 14))
        cls.workbook = load_workbook(cls.out)

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def test_sheet_order(self):
        self.assertEqual(self.workbook.sheetnames[:2], ["Cover", "Summary"])
        self.assertEqual(len(self.workbook.sheetnames), 8)

    def test_amounts_are_formulas_not_values(self):
        sheet = self.workbook["Concrete works"]
        self.assertEqual(sheet["F5"].value, '=IF(E5="","",ROUND(D5*E5,2))')
        self.assertEqual(sheet["D5"].value, 62.21)
        self.assertEqual(sheet["E5"].value, 198.0)

    def test_unpriced_item_blank_rate_and_flag(self):
        sheet = self.workbook["Finishes"]
        # Kitchen cabinets are the sixth Finishes item, row 10.
        self.assertIn(sheet["E10"].value, (None, ""))
        self.assertEqual(sheet["G10"].value, '=IF(E10="","Unpriced","")')

    def test_subtotal_formula(self):
        sheet = self.workbook["Preliminaries"]
        self.assertEqual(sheet["F9"].value, "=SUM(F5:F8)")

    def test_summary_links_and_named_inputs(self):
        summary = self.workbook["Summary"]
        formulas = [summary.cell(row=r, column=2).value
                    for r in range(1, summary.max_row + 1)]
        self.assertIn("='Preliminaries'!F9", formulas)
        self.assertIn("='Concrete works'!F11", formulas)
        self.assertTrue(any(isinstance(f, str) and "ContingencyPct" in f
                            for f in formulas))
        self.assertTrue(any(isinstance(f, str) and "GSTPct" in f
                            for f in formulas))
        self.assertIn("ContingencyPct", self.workbook.defined_names)
        self.assertIn("GSTPct", self.workbook.defined_names)

    def test_percentage_inputs_hold_their_values(self):
        # Regression test: the input cells once sat where the total rows
        # were later written, so the contingency input got overwritten
        # by the grand total formula.
        summary = self.workbook["Summary"]
        for name, expected in (("ContingencyPct", 5.0), ("GSTPct", 9.0)):
            ref = self.workbook.defined_names[name].attr_text
            cell_ref = ref.split("!")[1].replace("$", "")
            self.assertEqual(summary[cell_ref].value, expected, name)

    def test_cover_links_to_grand_total_and_states_words(self):
        cover = self.workbook["Cover"]
        values = [cover.cell(row=r, column=2).value
                  for r in range(1, cover.max_row + 1)]
        self.assertTrue(any(isinstance(v, str) and v.startswith("=Summary!B")
                            for v in values))
        self.assertTrue(any(isinstance(v, str) and v.endswith("only.")
                            for v in values))

    def test_formatting_basics(self):
        sheet = self.workbook["Concrete works"]
        self.assertEqual(sheet.freeze_panes, "A5")
        self.assertEqual(sheet.auto_filter.ref, "A4:G10")
        self.assertEqual(sheet["F5"].number_format, "#,##0.00")
        self.assertEqual(sheet.page_setup.orientation, "landscape")
        self.assertEqual(sheet.print_title_rows, "$4:$4")

    def test_check_passes_on_own_output(self):
        result = check_workbook(self.boq, self.out, Decimal("5"), Decimal("9"))
        self.assertTrue(result.ok, result.problems)
        self.assertGreater(result.checks_run, 100)

    def test_check_catches_a_tampered_formula(self):
        tampered = Path(self.tmp.name) / "tampered.xlsx"
        workbook = load_workbook(self.out)
        workbook["Concrete works"]["F5"] = 12345
        workbook.save(tampered)
        result = check_workbook(self.boq, tampered, Decimal("5"), Decimal("9"))
        self.assertFalse(result.ok)
        self.assertTrue(any("amount" in p for p in result.problems))


if __name__ == "__main__":
    unittest.main()
