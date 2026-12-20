# -*- coding: utf-8 -*-
from __future__ import annotations

import sys
import unittest
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from generate_amazon_push_version_compare import diff_number, summarize_version_delta  # noqa: E402


class AmazonPushVersionCompareTests(unittest.TestCase):
    def test_summarize_version_delta_keeps_currency_and_order_diffs(self) -> None:
        previous = {
            "marketplace": "amazon.com",
            "official_total_revenue": 100.0,
            "official_refund": 10.0,
            "official_net_income": 90.0,
            "official_platform_fees": 20.0,
            "official_orders": 9,
        }
        current = {
            "marketplace": "amazon.com",
            "official_total_revenue": 120.0,
            "official_refund": 8.0,
            "official_net_income": 112.0,
            "official_platform_fees": 25.0,
            "official_orders": 10,
        }

        row = summarize_version_delta("第一次", previous, "第二次", current)

        self.assertEqual(row["marketplace"], "amazon.com")
        self.assertEqual(row["official_net_income_diff"], 22.0)
        self.assertEqual(row["official_platform_fees_diff"], 5.0)
        self.assertEqual(row["official_orders_diff"], 1)
        self.assertEqual(row["status"], "CHANGED")

    def test_diff_number_handles_missing_values(self) -> None:
        self.assertIsNone(diff_number(None, 1.0))
        self.assertIsNone(diff_number(1.0, None))
        self.assertEqual(diff_number(1.0, 3.0), 2.0)


if __name__ == "__main__":
    unittest.main()
