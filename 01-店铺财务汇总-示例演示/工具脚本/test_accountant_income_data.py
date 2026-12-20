# -*- coding: utf-8 -*-
from __future__ import annotations

import sys
import unittest
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from generate_accountant_income_data import (  # noqa: E402
    config_purchase_invoice_rows,
    headers_for_period,
    reimbursement_reconciliation_summary,
)


class PurchaseLogisticsInvoiceRowsTest(unittest.TestCase):
    def test_uses_current_quarter_invoices_only(self) -> None:
        config = {
            "period": "2026Q2",
            "manual_costs": {
                "purchase_logistics_invoices": {
                    "note": "invoice basis",
                    "invoices": [
                        {
                            "invoice_date": "2026-04-15",
                            "category": "采购",
                            "vendor": "供应商A",
                            "invoice_no": "INV-Q2-1",
                            "amount_tax_included": 1000,
                        },
                        {
                            "invoice_date": "2026-06-30",
                            "category": "物流",
                            "vendor": "物流商B",
                            "invoice_no": "INV-Q2-2",
                            "amount_tax_included": "200.50",
                        },
                        {
                            "invoice_date": "2026-07-01",
                            "category": "采购",
                            "vendor": "供应商C",
                            "invoice_no": "INV-Q3-1",
                            "amount_tax_included": 999,
                        },
                    ],
                }
            },
        }

        rows, skipped = config_purchase_invoice_rows(config)

        self.assertEqual(len(rows), 2)
        self.assertEqual(len(skipped), 1)
        self.assertEqual({row["category"] for row in rows}, {"进货成本", "物流成本"})
        self.assertEqual(round(sum(row["amount"] for row in rows), 2), 1200.5)


class ReimbursementReconciliationTest(unittest.TestCase):
    def test_returns_none_without_config_section(self) -> None:
        self.assertIsNone(reimbursement_reconciliation_summary({"period": "2026Q2"}, {}))

    def test_sums_bank_payments_and_unpaid_invoices(self) -> None:
        config = {
            "period": "2026Q2",
            "manual_costs": {
                "reimbursement_reconciliation": {
                    "bank_payments": [
                        {"date": "2026-04-03", "payee": "甲", "category": "报销费用", "amount": 3618.83, "source": "截图"},
                        {"date": "2026-04-08", "payee": "甲", "category": "备用金", "amount": 3000.00, "source": "截图"},
                    ],
                    "expense_invoices": [
                        {"invoice_date": "2026-06-24", "category": "修车费", "vendor": "维修厂",
                         "invoice_no": "INV-1", "amount_tax_included": 1500.00, "payment_status": "未报销"},
                    ],
                }
            },
        }
        domestic_totals = {"报销费用": 3618.83, "备用金": 3000.0}

        summary = reimbursement_reconciliation_summary(config, domestic_totals)

        self.assertEqual(summary["expense_total"], 5118.83)
        self.assertEqual(summary["unpaid_invoice_total"], 1500.0)
        self.assertEqual(summary["reimbursement_difference"], 0.0)
        self.assertEqual(summary["advance_difference"], 0.0)


class DeliverableHeadersTest(unittest.TestCase):
    def test_default_extras_for_vat_company(self) -> None:
        config = {"period": "2026Q2", "vat_enabled": True}
        headers = headers_for_period(config)
        self.assertEqual(headers[3], "绑定的执照名称")
        self.assertIn("4-6月汇总进货成本（汇总不出来可暂不填写）", headers)
        self.assertIn("万里汇手续费提现(元)", headers)
        self.assertIn("VAT申报(人民币)", headers)
        self.assertEqual(headers[-1], "利润")

    def test_vat_column_hidden_when_vat_disabled(self) -> None:
        config = {"period": "2026Q2", "vat_enabled": False}
        headers = headers_for_period(config)
        self.assertNotIn("VAT申报(人民币)", headers)

    def test_merged_columns_from_deliverable(self) -> None:
        config = {
            "period": "2026Q2",
            "vat_enabled": True,
            "deliverable": {
                "purchase_label": "采购/物流发票价税合计",
                "extras": [
                    {"key": "reimbursement_fee", "label": "公司报销费用(元)"},
                    {"key": "amazon_support_fee", "label": "亚马逊业务支持费用(元)"},
                ],
            },
        }
        headers = headers_for_period(config)
        self.assertIn("4-6月采购/物流发票价税合计", headers)
        self.assertIn("公司报销费用(元)", headers)
        self.assertIn("亚马逊业务支持费用(元)", headers)
        self.assertNotIn("万里汇手续费提现(元)", headers)


if __name__ == "__main__":
    unittest.main()
