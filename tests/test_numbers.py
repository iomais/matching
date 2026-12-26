"""اختبارات الأرقام: الفاصلة فاصل آلاف بس، وأي قيمة غلط بترمي رسالة واضحة مش صفر."""
import importlib.util
import json
import pathlib
import sys
import unittest

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

spec = importlib.util.spec_from_file_location("hesabat_", ROOT / "hesabat_.py")
hb = importlib.util.module_from_spec(spec)
sys.modules["hesabat_"] = hb
spec.loader.exec_module(hb)


class NumbersTest(unittest.TestCase):
    def test_thousands_comma_is_accepted(self):
        self.assertEqual(hb.parse_amount("1,000"), 1000)
        self.assertEqual(hb.parse_amount("16,417,600"), 16417600)
        self.assertEqual(hb.parse_amount("1,000.50"), 1000.5)

    def test_decimal_comma_is_rejected(self):
        with self.assertRaises(ValueError) as cm:
            hb.parse_amount("12,5")
        self.assertIn("12,5", str(cm.exception))
        self.assertIn("فاصلة", str(cm.exception))

    def test_bad_grouping_is_rejected(self):
        for bad in ("1,00", "12,34", ",100", "1,,000"):
            with self.assertRaises(ValueError):
                hb.parse_amount(bad)

    def test_arabic_digits_are_accepted(self):
        self.assertEqual(hb.parse_amount("١٢٥"), 125)
        self.assertEqual(hb.parse_amount("١٢٥٠٠"), 12500)

    def test_arabic_comma_is_rejected(self):
        with self.assertRaises(ValueError):
            hb.parse_amount("12،5")

    def test_plain_numbers(self):
        self.assertEqual(hb.parse_amount(1000), 1000)
        self.assertEqual(hb.parse_amount(12.5), 12.5)
        self.assertEqual(hb.parse_amount("1000"), 1000)
        self.assertEqual(hb.parse_amount("12.5"), 12.5)

    def test_empty_is_zero_not_error(self):
        self.assertEqual(hb.to_num(""), 0)
        self.assertEqual(hb.to_num(None), 0)
        self.assertIsNone(hb.to_num(None, nullable=True))

    def test_text_is_rejected(self):
        with self.assertRaises(ValueError):
            hb.parse_amount("ألف")

    def test_clean_points_at_the_bad_cell(self):
        data = {
            "customers": [
                {"name": "جيرا", "rows": [
                    {"qty": 1, "price": 1000, "paid": 0},
                    {"qty": 1, "price": "12,5", "paid": 0},
                ]},
            ],
        }
        with self.assertRaises(ValueError) as cm:
            hb.clean(data)
        msg = str(cm.exception)
        self.assertIn("جيرا", msg)
        self.assertIn("سطر 2", msg)
        self.assertIn("السعر", msg)

    def test_clean_keeps_good_numbers_plain(self):
        data = {"customers": [{"name": "جيرا", "rows": [
            {"qty": 1, "price": "1,000", "paid": "٢٥٠", "total_override": None},
        ]}]}
        out = hb.clean(data)
        row = out["customers"][0]["rows"][0]
        self.assertEqual(row["price"], 1000)
        self.assertEqual(row["paid"], 250)
        self.assertIsNone(row["total_override"])
        text = json.dumps(out, ensure_ascii=False)
        self.assertIn('"price": 1000', text)      # رقم JSON، مش نص بفاصلة

    def test_real_data_file_still_loads(self):
        path = ROOT / "hesabat_data.json"
        if not path.exists():
            self.skipTest("no data file")
        raw = json.loads(path.read_text(encoding="utf-8"))
        out = hb.clean(raw)
        self.assertEqual(len(out["customers"]), len(raw["customers"]))


if __name__ == "__main__":
    unittest.main(verbosity=2)
