import sys
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from excel_boq_automation.model import BoqError, load_csv, sheet_name

SAMPLE = Path(__file__).resolve().parent.parent / "data" / "sample_boq.csv"


def write_csv(text: str) -> Path:
    handle = tempfile.NamedTemporaryFile(
        "w", suffix=".csv", delete=False, encoding="utf-8")
    handle.write(text)
    handle.close()
    return Path(handle.name)


class LoadCsvTests(unittest.TestCase):
    def test_sample_loads(self):
        boq = load_csv(SAMPLE)
        self.assertEqual(len(boq.items), 30)
        self.assertEqual(len(boq.trades), 6)
        self.assertEqual(boq.trades[0], "Preliminaries")
        self.assertEqual(len(boq.unpriced), 1)
        self.assertEqual(boq.unpriced[0].ref, "5.06")

    def test_aliases_and_money_formats(self):
        path = write_csv(
            "section,item,desc,unit,qty,price\n"
            'Concrete,A1,Slab concrete,m3,"1,200","SGD 168.50"\n')
        boq = load_csv(path)
        self.assertEqual(boq.items[0].quantity, Decimal("1200"))
        self.assertEqual(boq.items[0].rate, Decimal("168.50"))
        self.assertEqual(boq.items[0].amount, Decimal("202200.00"))

    def test_amount_rounds_to_cents(self):
        path = write_csv(
            "trade,ref,description,unit,quantity,rate\n"
            "Finishes,1,Paint,m2,3,11.855\n")
        boq = load_csv(path)
        self.assertEqual(boq.items[0].amount, Decimal("35.57"))

    def test_missing_column_is_an_error(self):
        path = write_csv("trade,description,quantity\nConcrete,Slab,10\n")
        with self.assertRaises(BoqError):
            load_csv(path)

    def test_blank_required_field_names_the_line(self):
        path = write_csv(
            "trade,ref,description,unit,quantity,rate\n"
            "Concrete,1,,m3,10,100\n")
        with self.assertRaisesRegex(BoqError, "line 2"):
            load_csv(path)

    def test_negative_quantity_rejected(self):
        path = write_csv(
            "trade,ref,description,unit,quantity,rate\n"
            "Concrete,1,Slab,m3,-5,100\n")
        with self.assertRaises(BoqError):
            load_csv(path)

    def test_non_numeric_rate_rejected(self):
        path = write_csv(
            "trade,ref,description,unit,quantity,rate\n"
            "Concrete,1,Slab,m3,5,soon\n")
        with self.assertRaises(BoqError):
            load_csv(path)

    def test_missing_file(self):
        with self.assertRaises(BoqError):
            load_csv("does_not_exist.csv")


class TotalsTests(unittest.TestCase):
    def test_totals_chain(self):
        path = write_csv(
            "trade,ref,description,unit,quantity,rate\n"
            "A,1,One,item,2,50000\n"
            "B,2,Two,item,1,0\n"
            "B,3,Unpriced,item,5,\n")
        boq = load_csv(path)
        totals = boq.totals(Decimal("5"), Decimal("9"))
        self.assertEqual(totals["subtotal"], Decimal("100000.00"))
        self.assertEqual(totals["contingency"], Decimal("5000.00"))
        self.assertEqual(totals["before_gst"], Decimal("105000.00"))
        self.assertEqual(totals["gst"], Decimal("9450.00"))
        self.assertEqual(totals["grand_total"], Decimal("114450.00"))

    def test_zero_rates_are_priced_not_unpriced(self):
        path = write_csv(
            "trade,ref,description,unit,quantity,rate\n"
            "A,1,Included elsewhere,item,1,0\n")
        boq = load_csv(path)
        self.assertEqual(boq.unpriced, [])
        self.assertEqual(boq.items[0].amount, Decimal("0.00"))


class SheetNameTests(unittest.TestCase):
    def test_banned_characters_replaced(self):
        self.assertEqual(sheet_name("M&E / Services: phase 1", set()),
                         "M&E - Services- phase 1")

    def test_long_name_truncated_to_31(self):
        name = sheet_name("A very long trade name that goes on and on", set())
        self.assertLessEqual(len(name), 31)

    def test_duplicates_and_reserved_names_get_suffixes(self):
        taken = set()
        self.assertEqual(sheet_name("Summary", taken), "Summary (2)")
        self.assertEqual(sheet_name("Concrete", taken), "Concrete")
        self.assertEqual(sheet_name("Concrete", taken), "Concrete (2)")


if __name__ == "__main__":
    unittest.main()
