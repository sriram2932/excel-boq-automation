import sys
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from excel_boq_automation.cli import main
from excel_boq_automation.words import money_in_words, number_in_words

ROOT = Path(__file__).resolve().parent.parent
SAMPLE = ROOT / "data" / "sample_boq.csv"


class WordsTests(unittest.TestCase):
    def test_small_numbers(self):
        self.assertEqual(number_in_words(0), "zero")
        self.assertEqual(number_in_words(7), "seven")
        self.assertEqual(number_in_words(21), "twenty-one")
        self.assertEqual(number_in_words(115), "one hundred fifteen")

    def test_large_numbers(self):
        self.assertEqual(
            number_in_words(1_234_567),
            "one million two hundred thirty-four thousand "
            "five hundred sixty-seven")

    def test_money_with_cents(self):
        self.assertEqual(
            money_in_words(Decimal("114450.00")),
            "One hundred fourteen thousand four hundred fifty "
            "Singapore dollars only.")
        self.assertEqual(
            money_in_words(Decimal("1.01")),
            "One Singapore dollars and one cent only.")
        self.assertTrue(money_in_words(Decimal("2.50")).endswith("fifty cents only."))

    def test_negative_rejected(self):
        with self.assertRaises(ValueError):
            money_in_words(Decimal("-1"))


class CliTests(unittest.TestCase):
    def test_build_check_totals_round_trip(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "boq.xlsx"
            self.assertEqual(main(["build", str(SAMPLE), "-o", str(out),
                                   "--project", "Test", "--date", "2026-12-14"]), 0)
            self.assertTrue(out.exists())
            self.assertEqual(main(["check", str(SAMPLE), str(out)]), 0)
            self.assertEqual(main(["totals", str(SAMPLE)]), 0)

    def test_template_refuses_to_overwrite(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "template.csv"
            self.assertEqual(main(["template", str(out)]), 0)
            self.assertEqual(main(["template", str(out)]), 2)
            self.assertEqual(main(["template", str(out), "--force"]), 0)

    def test_bad_input_returns_2(self):
        self.assertEqual(main(["totals", "no_such_file.csv"]), 2)


if __name__ == "__main__":
    unittest.main()
