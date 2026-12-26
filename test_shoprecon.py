#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook

import shoprecon

ROOT = Path(__file__).resolve().parent


class ReconciliationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp_dir = tempfile.TemporaryDirectory()
        cls.output = Path(cls.temp_dir.name) / "测试对账报告.xlsx"
        cls.report = shoprecon.run(
            ROOT / "examples" / "orders",
            ROOT / "examples" / "payments",
            cls.output,
        )

    @classmethod
    def tearDownClass(cls):
        cls.temp_dir.cleanup()

    def test_amount_parser(self):
        self.assertEqual(shoprecon.parse_amount("¥1,234.50"), Decimal("1234.50"))
        self.assertEqual(shoprecon.parse_amount("(20)"), Decimal("-20.00"))
        with self.assertRaises(ValueError):
            shoprecon.parse_amount("不是数字")

    def test_reconciliation_summary(self):
        summary = self.report["summary"]
        self.assertEqual(summary["orders"], 9)
        self.assertEqual(summary["expected"], Decimal("1309.00"))
        self.assertEqual(summary["paid"], Decimal("1199.00"))
        self.assertEqual(summary["difference"], Decimal("-110.00"))
        self.assertEqual(summary["matched"], 5)
        self.assertEqual(summary["unpaid"], 1)
        self.assertEqual(summary["mismatch"], 2)
        self.assertEqual(summary["duplicates"], 1)
        self.assertEqual(summary["unmatched_payments"], 1)
        self.assertEqual(summary["unmatched_amount"], Decimal("45.00"))
        self.assertEqual(summary["issues"], 1)

    def test_split_payments_are_combined(self):
        result = next(item for item in self.report["results"] if item["order_id"] == "A1002")
        self.assertEqual(result["paid"], Decimal("200.00"))
        self.assertEqual(result["payment_count"], 2)
        self.assertEqual(result["status"], "已匹配")

    def test_daily_summary(self):
        daily = {item["date"]: item for item in self.report["daily"]}
        self.assertEqual(daily["2026-12-20"]["expected"], Decimal("300.00"))
        self.assertEqual(daily["2026-12-20"]["paid"], Decimal("300.00"))
        self.assertEqual(daily["2026-12-22"]["difference"], Decimal("50.00"))

    def test_workbook_contains_formulas_and_hidden_sources(self):
        workbook = load_workbook(self.output, data_only=False)
        self.assertTrue(workbook["对账摘要"]["C5"].value.startswith("="))
        self.assertTrue(workbook["订单明细"]["D5"].value.startswith("="))
        self.assertEqual(workbook["原始订单"].sheet_state, "hidden")
        self.assertEqual(workbook["原始收款"].sheet_state, "hidden")

    def test_blank_date_uses_explicit_group(self):
        order = shoprecon.Record("BLANK-DATE", Decimal("10.00"), "", "test.xlsx", 2)
        payment = shoprecon.Record("BLANK-DATE", Decimal("10.00"), "", "test.xlsx", 2, "P-BLANK")
        report = shoprecon.create_report(Path(self.temp_dir.name) / "空日期报告.xlsx", [order], [payment], [])
        self.assertEqual(report["daily"][0]["date"], "未填写日期")
        workbook = load_workbook(Path(self.temp_dir.name) / "空日期报告.xlsx", data_only=False)
        self.assertIn(',"",', workbook["每日汇总"]["C5"].value)

    def test_configurable_columns(self):
        config = ROOT / "config.example.json"
        report = shoprecon.run(
            ROOT / "examples" / "orders",
            ROOT / "examples" / "payments",
            Path(self.temp_dir.name) / "配置测试报告.xlsx",
            config,
        )
        self.assertEqual(report["summary"]["orders"], 9)


if __name__ == "__main__":
    unittest.main(verbosity=2)
