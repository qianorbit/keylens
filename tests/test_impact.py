"""Workbook and native-contract tests for exact weighted inner-join sensitivity."""
import hashlib
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from datetime import date

from openpyxl import Workbook
from openpyxl.styles.numbers import BUILTIN_FORMATS
from keylens import ImpactReport, audit_impact
from keylens._native import NativeError, impact
from keylens import _impact


class WeightedImpactTests(unittest.TestCase):
    def setUp(self):
        self.tmp = TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)

    def workbook(self, name, measure, rows, *, measure_format=None, merged=False):
        path = self.root / name
        path.parent.mkdir(parents=True, exist_ok=True)
        wb = Workbook()
        ws = wb.active
        ws.title = "Orders" if measure == "quantity" else "Catalog"
        ws.append(["sku", measure])
        for key, fmt, value in rows:
            ws.append([key, value])
            ws.cell(ws.max_row, 1).number_format = fmt
            if measure_format:
                ws.cell(ws.max_row, 2).number_format = measure_format
        if merged:
            ws.merge_cells("B2:B3")
        wb.save(path)
        wb.close()
        return path

    def audit(self, left, right, **kw):
        return audit_impact(left, right, key="sku", left_quantity="quantity",
                            right_unit_price="price", mode=kw.pop("mode", "str"), **kw)

    def test_zero_net_can_hide_two_wrong_pairs_and_ranked_left_evidence(self):
        left = self.workbook("a/orders.xlsx", "quantity",
                             [(42, "00000", 3), (42, "00000", 5)])
        right = self.workbook("b/catalog.xlsx", "price",
                              [("00042", "General", "17.00"), (42, "General", "17.00")])
        result = self.audit(left, right, max_examples=1)
        self.assertIsInstance(result, ImpactReport)
        self.assertEqual(result.status, "fail")
        summary = result.summary
        self.assertEqual((summary["expected_pairs"], summary["imported_pairs"],
                          summary["false_matches"], summary["missed_matches"]), (2, 2, 2, 2))
        self.assertEqual([summary[k] for k in ("expected_value", "imported_value", "common_value",
                                              "false_value", "missed_value", "gross_value", "net_value")],
                         ["136.00", "136.00", "0.00", "136.00", "136.00", "272.00", "0.00"])
        row = next(i for i in result.issues if i["code"] == "ROW_IMPACT")
        self.assertEqual(row["left"]["coordinate"], "A3")
        self.assertEqual(row["quantity_cell"]["coordinate"], "B3")
        self.assertEqual(row["gross_value"], "170.00")
        pair_codes = [i["code"] for i in result.issues if i["code"] != "ROW_IMPACT"]
        self.assertEqual(sorted(pair_codes), ["FALSE_MATCH", "MISSED_MATCH"])
        decoded = json.loads(result.to_json())
        self.assertEqual(decoded["summary"]["inputs"][0]["sha256"], hashlib.sha256(left.read_bytes()).hexdigest())
        self.assertNotIn(str(self.root), result.to_json())

    def test_zero_quantity_still_means_pair_fail_not_pass(self):
        left = self.workbook("orders.xlsx", "quantity", [(42, "00000", 0)])
        right = self.workbook("catalog.xlsx", "price", [(42, "General", 0)])
        result = self.audit(left, right)
        self.assertEqual(result.status, "fail")
        self.assertEqual(result.summary["gross_value"], "0.00")
        self.assertEqual(result.summary["false_matches"], 1)
        self.assertEqual(result.issues[0]["code"], "FALSE_MATCH")

    def test_text_decimal_and_numeric_decimal_are_exact(self):
        left = self.workbook("orders.xlsx", "quantity", [("SKU", "General", "1.25")])
        right = self.workbook("catalog.xlsx", "price",
                              [("SKU", "General", 0.01), ("SKU", "General", "0.02")])
        result = self.audit(left, right, quantity_scale=2, price_scale=2)
        self.assertEqual(result.status, "pass")
        self.assertEqual(result.summary["expected_pairs"], 2)
        self.assertEqual(result.summary["common_value"], "0.0375")
        self.assertEqual(result.summary["gross_value"], "0.0000")

    def test_standard_numeric_currency_formats_use_stored_value_without_rounding(self):
        left = self.workbook("orders.xlsx", "quantity", [("SKU", "General", 2)])
        for fmt in ("#,##0.000", *(BUILTIN_FORMATS[k] for k in (*range(3, 9), *range(37, 45)))):
            with self.subTest(fmt=fmt):
                right = self.workbook("catalog.xlsx", "price", [("SKU", "General", 15.25)],
                                      measure_format=fmt)
                result = self.audit(left, right)
                self.assertEqual(result.status, "pass")
                self.assertEqual(result.summary["expected_value"], "30.50")
        for fmt in ("0.00%", "0.0E+00", "0,", ";;;"):
            right = self.workbook("catalog.xlsx", "price", [("SKU", "General", 1)],
                                  measure_format=fmt)
            self.assertEqual(self.audit(left, right).status, "incomplete")
        right = self.workbook("catalog.xlsx", "price", [("SKU", "General", 1.234)],
                              measure_format="#,##0.00")
        self.assertEqual(self.audit(left, right).summary["risk_counts"], {"MEASURE_SCALE_EXCEEDED": 1})

    def test_text_exact_beyond_js_safe_integer_and_overflow_fail_closed(self):
        left = self.workbook("orders.xlsx", "quantity", [("SKU", "General", "9007199254740993")])
        right = self.workbook("catalog.xlsx", "price", [("SKU", "General", "1")])
        result = self.audit(left, right, price_scale=0)
        self.assertEqual(json.loads(result.to_json())["summary"]["expected_value"], "9007199254740993")
        right = self.workbook("catalog.xlsx", "price", [("SKU", "General", "2048")])
        with self.assertRaisesRegex(NativeError, "64-bit monetary range"):
            self.audit(left, right, price_scale=0)

    def test_invalid_measure_no_totals_and_no_raw_business_data(self):
        right = self.workbook("catalog.xlsx", "price", [("SKU", "General", 1)])
        for bad in (None, True, -1, "1,000", "$100", "1e2", "1.500", " 1",
                    "0.0000000", "=SENSITIVE_FORMULA()", 1234567890123456,
                    "18446744073709551616", date(2024, 1, 1), "#DIV/0!"):
            left = self.workbook("orders.xlsx", "quantity", [("SKU", "General", bad)])
            result = self.audit(left, right, quantity_scale=2)
            with self.subTest(bad=bad):
                self.assertEqual(result.status, "incomplete")
                self.assertIsNone(result.summary["expected_value"])
                self.assertIsNone(result.summary["expected_pairs"])
                self.assertTrue(result.summary["risk_counts"])
                self.assertEqual(result.issues[0]["cell"]["coordinate"], "B2")
                self.assertNotIn("SENSITIVE_FORMULA", result.to_json())
        left = self.workbook("merged.xlsx", "quantity", [("SKU", "General", 1), ("SKU", "General", 2)],
                             merged=True)
        self.assertEqual(self.audit(left, right).summary["risk_counts"]["MERGED_MEASURE"], 2)

    def test_unknown_key_or_mode_unavailable_has_no_totals(self):
        left = self.workbook("orders.xlsx", "quantity", [(42.5, "General", 1)])
        right = self.workbook("catalog.xlsx", "price", [(42, "General", 2)])
        self.assertEqual(self.audit(left, right).status, "incomplete")
        left = self.workbook("orders.xlsx", "quantity", [(42, "General", 1)])
        right = self.workbook("catalog.xlsx", "price", [("NOT_NUMERIC", "General", 2)])
        result = self.audit(left, right, mode="default")
        self.assertEqual(result.status, "incomplete")
        self.assertIn("default", result.summary["errors"])
        self.assertIsNone(result.summary["gross_value"])

    def test_blank_key_even_without_partner_is_incomplete(self):
        for left_key, right_key in ((None, "SKU"), ("SKU", None), (None, None)):
            left = self.workbook("orders.xlsx", "quantity", [(left_key, "General", 1)])
            right = self.workbook("catalog.xlsx", "price", [(right_key, "General", 2)])
            result = self.audit(left, right)
            self.assertEqual(result.status, "incomplete")
            self.assertIsNone(result.summary["gross_value"])
            self.assertEqual(result.summary["risk_counts"]["MISSING_KEY"],
                             int(left_key is None) + int(right_key is None))

    def test_partial_composite_key_is_incomplete(self):
        inputs = []
        for side, measure, part in (("left", "quantity", None), ("right", "price", "X")):
            path = self.root / f"{side}.xlsx"
            wb = Workbook()
            wb.active.append(["sku", "region", measure])
            wb.active.append(["SKU", part, 1])
            wb.save(path)
            wb.close()
            inputs.append(path)
        report = audit_impact(*inputs, key=["sku", "region"], left_quantity="quantity",
                              right_unit_price="price", mode="str")
        self.assertEqual(report.status, "incomplete")
        self.assertEqual(report.summary["risk_counts"]["MISSING_KEY"], 1)

    def test_same_workbook_two_sheets_uses_one_captured_version(self):
        source = self.root / "same.xlsx"
        wb = Workbook()
        wb.active.title = "Orders"
        wb.active.append(["sku", "quantity"])
        wb.active.append(["SKU", 2])
        ws = wb.create_sheet("Catalog")
        ws.append(["sku", "price"])
        ws.append(["SKU", 3])
        wb.save(source)
        wb.close()
        old_bytes = source.read_bytes()
        original_snapshot = _impact._snapshot
        def mutate_original(path, directory, side, **kw):
            result = original_snapshot(path, directory, side, **kw)
            if side == "left":
                source.write_bytes(b"mutation")
            return result
        with patch("keylens._impact._snapshot", mutate_original):
            report = self.audit(source, source, left_sheet="Orders", right_sheet="Catalog")
        self.assertEqual(report.status, "pass")
        self.assertEqual(report.summary["expected_value"], "6.00")
        self.assertEqual([x["sha256"] for x in report.summary["inputs"]],
                         [hashlib.sha256(old_bytes).hexdigest()] * 2)

    def test_snapshot_same_basename_hashes_and_original_untouched(self):
        left = self.workbook("a/same.xlsx", "quantity", [("SKU", "General", 1)])
        right = self.workbook("b/same.xlsx", "price", [("SKU", "General", 2)])
        old_left, old_right = left.read_bytes(), right.read_bytes()
        original_reader = _impact.read_inputs
        copies = []
        def observe(left_copy, right_copy, *args, **kw):
            copies.extend((left_copy, right_copy))
            self.assertEqual(left_copy.name, right_copy.name)
            self.assertNotEqual(left_copy.parent, right_copy.parent)
            self.assertEqual(left_copy.read_bytes(), old_left)
            self.assertEqual(right_copy.read_bytes(), old_right)
            return original_reader(left_copy, right_copy, *args, **kw)
        with patch("keylens._impact.read_inputs", observe):
            result = self.audit(left, right)
        self.assertEqual(result.status, "pass")
        self.assertEqual(left.read_bytes(), old_left)
        self.assertEqual(right.read_bytes(), old_right)
        self.assertTrue(all(not copy.exists() for copy in copies))
        self.assertNotEqual(result.summary["inputs"][0]["sha256"], result.summary["inputs"][1]["sha256"])
        self.assertNotIn(str(copies[0].parent), result.to_json())

    def test_no_examples_does_not_suppress_totals(self):
        left = self.workbook("orders.xlsx", "quantity", [(42, "00000", 2)])
        right = self.workbook("catalog.xlsx", "price", [(42, "General", 3)])
        result = self.audit(left, right, max_examples=0)
        self.assertEqual(result.status, "fail")
        self.assertEqual(result.summary["gross_value"], "6.00")
        self.assertEqual(result.issues, [])

    def test_example_limit_rejected_before_any_workbook_read(self):
        missing = self.root / "missing.xlsx"
        with self.assertRaisesRegex(ValueError, "max_examples.*1000"):
            self.audit(missing, missing, max_examples=1001)
        left = self.workbook("orders.xlsx", "quantity", [])
        right = self.workbook("catalog.xlsx", "price", [])
        self.assertEqual(self.audit(left, right, max_examples=1000).status, "pass")

    def test_invalid_scales_and_native_weight_bounds(self):
        left = self.workbook("orders.xlsx", "quantity", [])
        right = self.workbook("catalog.xlsx", "price", [])
        for bad in (-1, 7, True, 2.0):
            with self.assertRaises(ValueError):
                self.audit(left, right, quantity_scale=bad)
        with self.assertRaises(ValueError):
            impact([1], [1], [2**64], 1)
        with self.assertRaises(ValueError):
            impact([0], [1], [1], 1)
        result = self.audit(left, right)
        self.assertEqual(result.status, "pass")
        self.assertEqual(result.summary["gross_value"], "0.00")


if __name__ == "__main__":
    unittest.main()
